
# =====================================================================
#  IZVOZ U EXCEL (.xlsx)
# =====================================================================
# Fajl se pravi bez Excela: Open XML paket (zip sa XML dijelovima) preko System.IO.Compression.
# Datumi su pravi Excel datumi, brojevi su brojevi; zaglavlje je zamrznuto i ima filter.
# Isti kod kao u Posalji-Izvjestaje.ps1 (izgled sa grupama, listovi Sumarno i Analitika sa grafikonima; 3.29; 3.30: oko 2x brze)
# Cijena sa akcijskim popustom u Excelu / PDF-u (Cer IT 3.42.0 / skripta 1.22.0): u celiji je nova cijena (zbirovi, grupe i
# analitika je racunaju kao broj), a prikaze se kao precrtana stara cijena i nova cijena crvenom bojom u istoj celiji.
if (-not ('CerAkcPrice' -as [type])) {
    Add-CerType 'CerAkcPrice' @'
using System;
using System.Globalization;
// Cijena sa akcijskim popustom za izvoz (Cer IT 3.42.0): racuna se kao nova cijena (zbirovi, grupe), a Excel / PDF je prikazu
// kao precrtanu staru i novu cijenu crvenom bojom u istoj celiji.
public sealed class CerAkcPrice : IConvertible, IFormattable, IComparable {
    public readonly decimal New;
    public readonly decimal Old;
    public CerAkcPrice(decimal nw, decimal old) { New = nw; Old = old; }
    public static implicit operator decimal(CerAkcPrice p) { return p.New; }
    public static explicit operator double(CerAkcPrice p) { return (double)p.New; }
    public override string ToString() { return New.ToString(CultureInfo.InvariantCulture); }
    public string ToString(string format, IFormatProvider provider) { return New.ToString(format, provider); }
    public int CompareTo(object o) {
        if (o == null || o is DBNull) return 1;
        CerAkcPrice p = o as CerAkcPrice;
        decimal v = (p != null) ? p.New : Convert.ToDecimal(o, CultureInfo.InvariantCulture);
        return New.CompareTo(v);
    }
    public TypeCode GetTypeCode() { return TypeCode.Object; }
    public bool ToBoolean(IFormatProvider p) { return New != 0m; }
    public byte ToByte(IFormatProvider p) { return Convert.ToByte(New); }
    public char ToChar(IFormatProvider p) { throw new InvalidCastException(); }
    public DateTime ToDateTime(IFormatProvider p) { throw new InvalidCastException(); }
    public decimal ToDecimal(IFormatProvider p) { return New; }
    public double ToDouble(IFormatProvider p) { return (double)New; }
    public short ToInt16(IFormatProvider p) { return Convert.ToInt16(New); }
    public int ToInt32(IFormatProvider p) { return Convert.ToInt32(New); }
    public long ToInt64(IFormatProvider p) { return Convert.ToInt64(New); }
    public sbyte ToSByte(IFormatProvider p) { return Convert.ToSByte(New); }
    public float ToSingle(IFormatProvider p) { return (float)New; }
    public string ToString(IFormatProvider p) { return New.ToString(p); }
    public object ToType(Type t, IFormatProvider p) { return Convert.ChangeType(New, t, p); }
    public ushort ToUInt16(IFormatProvider p) { return Convert.ToUInt16(New); }
    public uint ToUInt32(IFormatProvider p) { return Convert.ToUInt32(New); }
    public ulong ToUInt64(IFormatProvider p) { return Convert.ToUInt64(New); }
}
'@
}
function Get-XlsxColName([int]$i) {          # 0 -> A, 25 -> Z, 26 -> AA
    $s = ''
    $n = $i + 1
    while ($n -gt 0) {
        $m = [int](($n - 1) % 26)
        $s = [string][char](65 + $m) + $s
        $n = [int][math]::Floor(($n - 1) / 26)
    }
    return $s
}

function ConvertTo-XmlText([string]$s) {
    if (-not $s) { return '' }
    if ($s -match '[\x00-\x08\x0B\x0C\x0E-\x1F]') { $s = [regex]::Replace($s, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '') }
    return [System.Security.SecurityElement]::Escape($s)
}

# $headers = nazivi kolona, $rows = lista nizova vrijednosti (po redu kolona)
# Izgled tabele ($layout, opciono): @{ Groups = lista @{ Title; Rows }; Gap = 1 / 2 (prazni redovi izmedju grupa); TitleRow = $true / $false }
# Bez $layout: obicna tabela iz $rows. Sa $layout: svaka grupa svojom bojom (paleta se ponavlja), naslovni red grupe (naziv i
# broj artikala) i prazni redovi izmedju grupa; $rows se tada ne koristi. Sheets = $true (kartice, 3.31.0 / 1.18.0): svaka grupa na
# svom listu (naziv lista = Key grupe, boja jezicka iz palete), najvise 100 listova - vise grupa ide u boje na jednom listu.
# Dodatni listovi ($extra, opciono, 1.13.0): @{ Summary = blokovi za list Sumarno; Analytics = list Analitika sa grafikonima }
$XlsxPalette = @(
    @('FFFDEBD3', 'FFF7C08A'),      # narandzasta   (svijetla za stavke, jaca za naslov grupe)
    @('FFDCEBFB', 'FF9CC4EE'),      # plava
    @('FFDFF3E4', 'FF97D3A6'),      # zelena
    @('FFEDE3FA', 'FFC3A8EC'),      # ljubicasta
    @('FFFFF4CC', 'FFF2D46B'),      # zuta
    @('FFD8F2F2', 'FF8CCFCF'),      # tirkizna
    @('FFFBE1EA', 'FFEBA1BA'),      # roza
    @('FFEAEAEA', 'FFBDBDBD'))      # siva
# 3.72.0 / 1.37.0: izgled tabele u Excelu i PDF-u - tema boja, zaglavlje, naizmjenicno osjenceni redovi, linije. Isti kod je u
# Cer IT-u (06) i u Posalji-Izvjestaje.ps1. $TblLook ($null = kao ranije) citaju Write-Xlsx i Write-CerPdf.
# 3.74.0 / 1.38.0: 27 boja (nove imaju samo Base - Deep, Light i Zebra se izracunaju), zaglavlja Tamna boja teme i Okvir u boji,
# gustina redova (zbijeno / normalno / prozracno).
$TblThemes = [ordered]@{
    CEROVO     = @{ Name = 'Narandžasta (CEROVO)'; Base = '#E8830C'; Deep = '#8A4B06'; Light = '#FDEBD3'; Zebra = '#FFF4E6' }
    TERAKOTA   = @{ Name = 'Terakota';             Base = '#C2410C' }
    JANTAR     = @{ Name = 'Jantar';               Base = '#D97706' }
    ZLATNA     = @{ Name = 'Zlatna';               Base = '#B7791F' }
    LIMETA     = @{ Name = 'Limeta';               Base = '#65A30D' }
    MASLINASTA = @{ Name = 'Maslinasta';           Base = '#6B7F2A' }
    ZELENA     = @{ Name = 'Zelena';               Base = '#059669'; Deep = '#065F46'; Light = '#D1FAE5'; Zebra = '#EBF8F2' }
    SMARAGD    = @{ Name = 'Smaragd';              Base = '#047857' }
    TIRKIZNA   = @{ Name = 'Tirkizna';             Base = '#0F7B8A'; Deep = '#0B4F59'; Light = '#CCEFF2'; Zebra = '#E9F6F7' }
    CIJAN      = @{ Name = 'Cijan';                Base = '#0891B2' }
    NEBO       = @{ Name = 'Nebo';                 Base = '#0284C7' }
    PLAVA      = @{ Name = 'Plava';                Base = '#2563EB'; Deep = '#1E3A8A'; Light = '#DBEAFE'; Zebra = '#EEF4FF' }
    PONOCNA    = @{ Name = 'Ponoćna plava';        Base = '#1E3A8A' }
    INDIGO     = @{ Name = 'Indigo';               Base = '#4F46E5' }
    LJUBICASTA = @{ Name = 'Ljubičasta';           Base = '#7C3AED'; Deep = '#4C1D95'; Light = '#EDE9FE'; Zebra = '#F4F0FF' }
    AMETIST    = @{ Name = 'Ametist';              Base = '#9333EA' }
    FUKSIJA    = @{ Name = 'Fuksija';              Base = '#C026D3' }
    ROZA       = @{ Name = 'Roza';                 Base = '#DB2777'; Deep = '#831843'; Light = '#FCE7F3'; Zebra = '#FDF0F6' }
    MALINA     = @{ Name = 'Malina';               Base = '#E11D48' }
    CRVENA     = @{ Name = 'Crvena';               Base = '#DC2626'; Deep = '#7F1D1D'; Light = '#FEE2E2'; Zebra = '#FEF1F1' }
    BORDO      = @{ Name = 'Bordo';                Base = '#9F1239' }
    COKOLADA   = @{ Name = 'Čokolada';             Base = '#7C4A2D' }
    PIJESAK    = @{ Name = 'Pijesak';              Base = '#9C7F55' }
    SKRILJAC   = @{ Name = 'Škriljac';             Base = '#475569' }
    GRAFIT     = @{ Name = 'Grafit';               Base = '#334155'; Deep = '#0F172A'; Light = '#E2E8F0'; Zebra = '#F1F4F8' }
    SIVA       = @{ Name = 'Siva (za štampu)';     Base = '#4B5563'; Deep = '#111827'; Light = '#E5E7EB'; Zebra = '#F2F2F3' }
    CRNA       = @{ Name = 'Crna';                 Base = '#111827' }
}
$TblHeads = [ordered]@{ PUNO = 'Puna boja'; TAMNO = 'Tamna boja teme'; SVIJETLO = 'Svijetla boja'; OKVIR = 'Okvir u boji'; LINIJA = 'Samo linija'; SIVO = 'Sivo (klasično)' }
$TblGrids = [ordered]@{ BEZ = 'Bez linija'; REDOVI = 'Linije između redova'; MREZA = 'Mreža (uokvirene ćelije)' }
$TblDens = [ordered]@{ NORMALNO = 'Normalni redovi'; ZBIJENO = 'Zbijeni (više redova na strani)'; PROZRACNO = 'Prozračni (veći razmak)' }
$TblLook = $null
# mjesavina boja: $t = udio druge boje (0..1), npr. svijetla nijansa = mjesavina sa bijelom
function Get-TblMix([string]$a, [string]$b, [double]$t) {
    $c = foreach ($i in 1, 3, 5) { [int][Math]::Round([Convert]::ToInt32($a.Substring($i, 2), 16) * (1 - $t) + [Convert]::ToInt32($b.Substring($i, 2), 16) * $t) }
    return ('#{0:X2}{1:X2}{2:X2}' -f $c[0], $c[1], $c[2])
}
# tema (kljuc iz $TblThemes), zaglavlje, naizmjenicni redovi, linije, gustina -> boje; nepoznata tema = $null (izgled kao ranije)
function Get-TblLook($tema, $zag, $zebra, $lin, $gust = $null, $grupe = $null) {
    $t = ([string]$tema).Trim().ToUpperInvariant()
    if (-not $t -or -not $TblThemes.Contains($t)) { return $null }
    $th = $TblThemes[$t]
    $base = [string]$th.Base
    $deep = $(if ($th.Deep) { [string]$th.Deep } else { Get-TblMix $base '#000000' 0.45 })
    $light = $(if ($th.Light) { [string]$th.Light } else { Get-TblMix $base '#FFFFFF' 0.82 })
    $zeb = $(if ($th.Zebra) { [string]$th.Zebra } else { Get-TblMix $base '#FFFFFF' 0.93 })
    $z = ([string]$zag).Trim().ToUpperInvariant(); if (-not $TblHeads.Contains($z)) { $z = 'PUNO' }
    $l = ([string]$lin).Trim().ToUpperInvariant(); if (-not $TblGrids.Contains($l)) { $l = 'BEZ' }
    $g = ([string]$gust).Trim().ToUpperInvariant(); if (-not $TblDens.Contains($g)) { $g = 'NORMALNO' }
    $zb = $true
    if ($null -ne $zebra) { $zb = @('0', 'false', 'ne', 'no', 'off') -notcontains ([string]$zebra).Trim().ToLowerInvariant() }
    $r = @{ Tema = $t; Zaglavlje = $z; Zebra = $zb; Linije = $l; Gustina = $g; Base = $base; Deep = $deep; Light = $light; ZebraBg = $zeb; Grid = '#D3D8DE'; HeadBox = $false }
    $r.Grupe = ($null -ne $grupe -and @('1', 'true', 'da', 'yes', 'on') -contains ([string]$grupe).Trim().ToLowerInvariant())     # 4.3.0 / 1.40.0: tema i za grupe
    switch ($z) {
        'PUNO'     { $r.HeadBg = $base;     $r.HeadFg = '#FFFFFF'; $r.HeadLine = $deep;     $r.HeadLineW = 0.8 }
        'TAMNO'    { $r.HeadBg = $deep;     $r.HeadFg = '#FFFFFF'; $r.HeadLine = $base;     $r.HeadLineW = 1.8 }
        'SVIJETLO' { $r.HeadBg = $light;    $r.HeadFg = $deep;     $r.HeadLine = $base;     $r.HeadLineW = 1.0 }
        'OKVIR'    { $r.HeadBg = $zeb;      $r.HeadFg = $deep;     $r.HeadLine = $base;     $r.HeadLineW = 1.0; $r.HeadBox = $true }
        'LINIJA'   { $r.HeadBg = '';        $r.HeadFg = $deep;     $r.HeadLine = $base;     $r.HeadLineW = 1.6 }
        default    { $r.HeadBg = '#EEF1F4'; $r.HeadFg = '#2B3138'; $r.HeadLine = '#C9D0D6'; $r.HeadLineW = 0.6 }
    }
    switch ($g) { 'ZBIJENO' { $r.PdfFont = 6.8; $r.PdfPad = 2.2 } 'PROZRACNO' { $r.PdfFont = 8.2; $r.PdfPad = 4.6 } default { $r.PdfFont = 0; $r.PdfPad = 0 } }
    return $r
}
# 4.3.0 / 1.40.0: boje grupa u Excelu (@(stavka, naslov grupe) kao $XlsxPalette, isti broj boja jer od njega zavise indeksi stilova).
# Bez izgleda ili bez opcije Grupe = dosadasnje boje; sa opcijom: grupe naizmjenicno u dvije nijanse teme. -Hex: '#RRGGBB' umjesto 'FFRRGGBB'.
function Get-TblGroupPal($look, [switch]$Hex) {
    $out = New-Object System.Collections.ArrayList
    $on = ($null -ne $look -and [bool]$look.Grupe)
    $a = $null; $b = $null
    if ($on) { $a = @([string]$look.ZebraBg, [string]$look.Light); $b = @('#FFFFFF', (Get-TblMix ([string]$look.Light) ([string]$look.Base) 0.2)) }
    for ($k = 0; $k -lt $XlsxPalette.Count; $k++) {
        $pr = $(if (-not $on) { @(('#' + ([string]$XlsxPalette[$k][0]).Substring(2)), ('#' + ([string]$XlsxPalette[$k][1]).Substring(2))) } elseif ($k % 2) { $b } else { $a })
        if ($Hex) { [void]$out.Add(@($pr[0].ToUpperInvariant(), $pr[1].ToUpperInvariant())) }
        else { [void]$out.Add(@(('FF' + $pr[0].TrimStart('#').ToUpperInvariant()), ('FF' + $pr[1].TrimStart('#').ToUpperInvariant()))) }
    }
    return , $out.ToArray()
}
# izgled tabele u gotov Excel (dijelovi paketa prije zapisa): stil zaglavlja kolona (drugi stil u cellXfs) dobija svoj font, podlogu i
# liniju (OKVIR: okvir oko svake celije zaglavlja); listovi sa tabelom (autoFilter) uslovno formatiranje - naizmjenicni redovi (ne u
# tabeli sa bojama grupa) i linije; PROZRACNO: visi redovi
# 3.74.0 / 1.38.0: zaglavlje firme u Excelu (kao na fakturama) - logo lijevo, tekst A (podebljano) i B desno, tanka linija ispod.
# $fh = @{ Mode = 1 (prvi list) | 2 (svi listovi sa tabelom); TextA; TextB; Png = @{ Bytes; W; H } }. Listovi se pomjere za 2 reda
# (zaglavlje + razmak): celije, dimenzija, zamrznuti dio, filter, spojene celije, sidra slika i _FilterDatabase. Poziva se prije
# Set-XlsxTblLook (on cita pomjereno zaglavlje tabele).
function Set-XlsxLetterhead($parts, $fh) {
    if ($null -eq $fh -or [int]$fh.Mode -le 0) { return }
    $ta = ([string]$fh.TextA).Trim(); $tb = ([string]$fh.TextB).Trim()
    $png = $fh.Png
    if (-not $ta -and -not $tb -and $null -eq $png) { return }
    $N = 2
    $esc = { param($s) [System.Security.SecurityElement]::Escape([string]$s) }
    $st = [string]$parts['xl/styles.xml']
    $nBord = [int]([regex]::Match($st, '<borders count="(\d+)"').Groups[1].Value)
    $nXf = [int]([regex]::Match($st, '<cellXfs count="(\d+)"').Groups[1].Value)
    $st = $st.Replace('</borders>', '<border><left/><right/><top/><bottom style="thin"><color rgb="FFD9DEE3"/></bottom><diagonal/></border></borders>')
    $st = [regex]::Replace($st, '<borders count="\d+"', '<borders count="' + ($nBord + 1) + '"')
    $st = $st.Replace('</cellXfs>', '<xf numFmtId="0" fontId="0" fillId="0" borderId="' + $nBord + '" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="right" vertical="center" wrapText="1"/></xf></cellXfs>')
    $st = [regex]::Replace($st, '<cellXfs count="\d+"', '<cellXfs count="' + ($nXf + 1) + '"')
    $parts['xl/styles.xml'] = $st
    # tekst: redovi A (13 pt, podebljano) i B (9 pt, sivo); visina reda po broju redova i logu
    $la = @(if ($ta) { $ta -split "`r?`n" | Where-Object { $_.Trim() } })
    $lb = @(if ($tb) { $tb -split "`r?`n" | Where-Object { $_.Trim() } })
    $runs = ''
    if ($la.Count -gt 0) { $runs += '<r><rPr><b/><sz val="13"/><color rgb="FF1F2328"/><rFont val="Calibri"/><family val="2"/></rPr><t xml:space="preserve">' + (& $esc ($la -join "`n")) + '</t></r>' }
    if ($lb.Count -gt 0) { $runs += '<r><rPr><sz val="9"/><color rgb="FF5F6B76"/><rFont val="Calibri"/><family val="2"/></rPr><t xml:space="preserve">' + $(if ($la.Count -gt 0) { "`n" } else { '' }) + (& $esc ($lb -join "`n")) + '</t></r>' }
    $lw = 0; $lh = 0
    if ($null -ne $png -and [int]$png.W -gt 0 -and [int]$png.H -gt 0) { $sc = [Math]::Min(220.0 / [int]$png.W, 60.0 / [int]$png.H); $lw = [Math]::Max(1, [int][Math]::Round([int]$png.W * $sc)); $lh = [Math]::Max(1, [int][Math]::Round([int]$png.H * $sc)) }
    $ht = [Math]::Max(($lh * 0.75) + 10, $la.Count * 17.5 + $lb.Count * 12.5 + 10)
    $ht = [Math]::Round([Math]::Max(30, [Math]::Min(160, $ht)), 1)
    $sheetIdx = 0; $nF = 0
    $keys = @($parts.Keys | Where-Object { $_ -match '^xl/worksheets/sheet(\d+)\.xml$' } | Sort-Object { [int]([regex]::Match($_, '(\d+)\.xml$').Groups[1].Value) })
    foreach ($k in $keys) {
        $sheetIdx++
        $x = [string]$parts[$k]
        if ([int]$fh.Mode -eq 1 -and $sheetIdx -gt 1) { break }
        if ($sheetIdx -gt 1 -and $x -notmatch '<autoFilter ') { continue }
        $md = [regex]::Match($x, '<dimension ref="A1:([A-Z]+)(\d+)"/>')
        if (-not $md.Success) { continue }
        $lastCol = $md.Groups[1].Value
        $sh = { param($m) $m.Groups[1].Value + ([int]$m.Groups[2].Value + $N) }
        $x = [regex]::Replace($x, '(<row r=")(\d+)', $sh)
        $x = [regex]::Replace($x, '(<c r="[A-Z]+)(\d+)', $sh)
        $x = [regex]::Replace($x, '(<dimension ref="A1:[A-Z]+)(\d+)', $sh)
        $x = [regex]::Replace($x, '(<pane [^>]*ySplit=")(\d+)', $sh)
        $x = [regex]::Replace($x, '(<pane [^>]*topLeftCell="[A-Z]+)(\d+)', $sh)
        $x = [regex]::Replace($x, '(<selection [^>]*(?:activeCell|sqref)="[A-Z]+)(\d+)', $sh)
        $x = [regex]::Replace($x, '<(autoFilter|mergeCell) ref="([A-Z]+)(\d+):([A-Z]+)(\d+)"', { param($m) '<' + $m.Groups[1].Value + ' ref="' + $m.Groups[2].Value + ([int]$m.Groups[3].Value + $N) + ':' + $m.Groups[4].Value + ([int]$m.Groups[5].Value + $N) + '"' })
        # red zaglavlja: tekst desno u spojenim celijama A1:<zadnja>1 (logo lezi preko lijevog dijela), pa prazan red
        $cells = '<c r="A1" s="' + $nXf + '" t="inlineStr"><is>' + $(if ($runs) { $runs } else { '<t></t>' }) + '</is></c>'
        $ci = 0; foreach ($ch in $lastCol.ToCharArray()) { $ci = $ci * 26 + ([int]$ch - 64) }
        for ($c = 2; $c -le $ci; $c++) {
            $nm = ''; $v = $c; while ($v -gt 0) { $r0 = ($v - 1) % 26; $nm = [char](65 + $r0) + $nm; $v = [int][Math]::Floor(($v - 1) / 26) }
            $cells += '<c r="' + $nm + '1" s="' + $nXf + '"/>'
        }
        $head = '<row r="1" ht="' + $ht.ToString([System.Globalization.CultureInfo]::InvariantCulture) + '" customHeight="1">' + $cells + '</row><row r="2" ht="6" customHeight="1"/>'
        $isd = $x.IndexOf('<sheetData>')
        if ($isd -ge 0) { $x = $x.Substring(0, $isd + 11) + $head + $x.Substring($isd + 11) } else { $x = $x.Replace('<sheetData/>', '<sheetData>' + $head + '</sheetData>') }
        if ($ci -gt 1) {
            $mc = '<mergeCell ref="A1:' + $lastCol + '1"/>'
            $mm = [regex]::Match($x, '<mergeCells count="(\d+)">')
            if ($mm.Success) { $x = $x.Replace($mm.Value, '<mergeCells count="' + ([int]$mm.Groups[1].Value + 1) + '">' + $mc) }
            else {
                $ia = $x.IndexOf('<autoFilter '); $at = $(if ($ia -ge 0) { $x.IndexOf('/>', $ia) + 2 } else { $x.IndexOf('</sheetData>') + 12 })
                $x = $x.Substring(0, $at) + '<mergeCells count="1">' + $mc + '</mergeCells>' + $x.Substring($at)
            }
        }
        # _FilterDatabase ovog lista
        if ($parts.Contains('xl/workbook.xml')) {
            $li = $sheetIdx - 1
            $parts['xl/workbook.xml'] = [regex]::Replace([string]$parts['xl/workbook.xml'], '(<definedName name="_xlnm\._FilterDatabase" localSheetId="' + $li + '"[^>]*>[^<]*?\$[A-Z]+\$)(\d+)(:\$[A-Z]+\$)(\d+)',
                { param($m) $m.Groups[1].Value + ([int]$m.Groups[2].Value + $N) + $m.Groups[3].Value + ([int]$m.Groups[4].Value + $N) })
        }
        # crtez lista (slike artikala): pomjeri sidra; logo dodaj u isti ili novi crtez
        $relK = 'xl/worksheets/_rels/' + [System.IO.Path]::GetFileName($k) + '.rels'
        $drK = $null
        if ($parts.Contains($relK)) {
            $mr = [regex]::Match([string]$parts[$relK], 'Type="[^"]*/drawing" Target="\.\./drawings/([^"]+)"')
            if ($mr.Success) { $drK = 'xl/drawings/' + $mr.Groups[1].Value }
        }
        if ($null -ne $drK -and $parts.Contains($drK)) {
            $parts[$drK] = [regex]::Replace([string]$parts[$drK], '(<xdr:row>)(\d+)', $sh)
        }
        if ($lw -gt 0) {
            if (-not $parts.Contains('xl/media/cer_firma.png')) { $parts['xl/media/cer_firma.png'] = [byte[]]$png.Bytes }
            $nsR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
            $hd = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' + "`r`n"
            if ($null -eq $drK -or -not $parts.Contains($drK)) {
                $nF++
                $drK = 'xl/drawings/drawing_firma' + $nF + '.xml'
                $parts[$drK] = $hd + '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + $nsR + '"></xdr:wsDr>'
                $rel = '<Relationship Id="rIdCerFirma" Type="' + $nsR + '/drawing" Target="../drawings/drawing_firma' + $nF + '.xml"/>'
                if ($parts.Contains($relK)) { $parts[$relK] = ([string]$parts[$relK]).Replace('</Relationships>', $rel + '</Relationships>') }
                else { $parts[$relK] = $hd + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $rel + '</Relationships>' }
                $x = $x.Replace('</worksheet>', '<drawing r:id="rIdCerFirma"/></worksheet>')
                $parts['[Content_Types].xml'] = ([string]$parts['[Content_Types].xml']).Replace('</Types>', '<Override PartName="/' + $drK + '" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/></Types>')
            }
            $drRel = 'xl/drawings/_rels/' + [System.IO.Path]::GetFileName($drK) + '.rels'
            $rl = '<Relationship Id="rIdCerLogo" Type="' + $nsR + '/image" Target="../media/cer_firma.png"/>'
            if ($parts.Contains($drRel)) { $parts[$drRel] = ([string]$parts[$drRel]).Replace('</Relationships>', $rl + '</Relationships>') }
            else { $parts[$drRel] = $hd + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $rl + '</Relationships>' }
            $oy = [Math]::Max(2, [int](($ht / 0.75 - $lh) / 2))
            $lgId = 1; foreach ($mi in [regex]::Matches([string]$parts[$drK], 'cNvPr id="(\d+)"')) { $lgId = [Math]::Max($lgId, [int]$mi.Groups[1].Value) }; $lgId++
            $an = '<xdr:oneCellAnchor><xdr:from><xdr:col>0</xdr:col><xdr:colOff>' + (4 * 9525) + '</xdr:colOff><xdr:row>0</xdr:row><xdr:rowOff>' + ($oy * 9525) + '</xdr:rowOff></xdr:from>' +
                  '<xdr:ext cx="' + ($lw * 9525) + '" cy="' + ($lh * 9525) + '"/><xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + $lgId + '" name="Logo firme"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
                  '<xdr:blipFill><a:blip r:embed="rIdCerLogo"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
                  '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + ($lw * 9525) + '" cy="' + ($lh * 9525) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic><xdr:clientData/></xdr:oneCellAnchor>'
            $parts[$drK] = ([string]$parts[$drK]).Replace('</xdr:wsDr>', $an + '</xdr:wsDr>')
        }
        $parts[$k] = $x
    }
    if ($parts.Contains('xl/media/cer_firma.png') -and ([string]$parts['[Content_Types].xml']) -notmatch 'Extension="png"') {
        $parts['[Content_Types].xml'] = ([string]$parts['[Content_Types].xml']).Replace('</Types>', '<Default Extension="png" ContentType="image/png"/></Types>')
    }
}
function Set-XlsxTblLook($parts, $look, [int]$nPal) {
    $hx = { param($c) 'FF' + ([string]$c).TrimStart('#').ToUpperInvariant() }
    $st = [string]$parts['xl/styles.xml']
    $cnt = { param($tag) [int]([regex]::Match($st, '<' + $tag + ' count="(\d+)"').Groups[1].Value) }
    $nFont = & $cnt 'fonts'; $nFill = & $cnt 'fills'; $nBord = & $cnt 'borders'
    $st = $st.Replace('</fonts>', '<font><b/><sz val="11"/><color rgb="' + (& $hx $look.HeadFg) + '"/><name val="Calibri"/><family val="2"/></font></fonts>')
    $fill = $(if ($look.HeadBg) { '<fill><patternFill patternType="solid"><fgColor rgb="' + (& $hx $look.HeadBg) + '"/><bgColor indexed="64"/></patternFill></fill>' } else { '<fill><patternFill patternType="none"/></fill>' })
    $st = $st.Replace('</fills>', $fill + '</fills>')
    $g = '<color rgb="' + (& $hx $look.Grid) + '"/>'
    $hl = '<color rgb="' + (& $hx $look.HeadLine) + '"/>'
    $side = $(if ($look.HeadBox) { '<left style="thin">' + $hl + '</left><right style="thin">' + $hl + '</right><top style="thin">' + $hl + '</top>' }
              elseif ($look.Linije -eq 'MREZA') { '<left style="thin">' + $g + '</left><right style="thin">' + $g + '</right><top style="thin">' + $g + '</top>' } else { '<left/><right/><top/>' })
    $st = $st.Replace('</borders>', '<border>' + $side + '<bottom style="' + $(if ($look.HeadLineW -ge 1.5) { 'medium' } else { 'thin' }) + '">' + $hl + '</bottom><diagonal/></border></borders>')
    $st = [regex]::Replace($st, '<fonts count="\d+"', '<fonts count="' + ($nFont + 1) + '"')
    $st = [regex]::Replace($st, '<fills count="\d+"', '<fills count="' + ($nFill + 1) + '"')
    $st = [regex]::Replace($st, '<borders count="\d+"', '<borders count="' + ($nBord + 1) + '"')
    $ci = $st.IndexOf('<cellXfs'); $x1 = $st.IndexOf('<xf ', $ci); $x2 = $st.IndexOf('<xf ', $x1 + 4); $x2e = $st.IndexOf('>', $x2)
    if ($ci -ge 0 -and $x1 -gt $ci -and $x2 -gt $x1 -and $x2e -gt $x2) {
        $tag = $st.Substring($x2, $x2e - $x2 + 1)
        $new = $tag -replace 'fontId="\d+"', ('fontId="' + $nFont + '"') -replace 'fillId="\d+"', ('fillId="' + $nFill + '"') -replace 'borderId="\d+"', ('borderId="' + $nBord + '"')
        if ($new -notmatch 'applyBorder') { $new = $new.Replace(' xfId="0"', ' xfId="0" applyBorder="1"') }
        $st = $st.Substring(0, $x2) + $new + $st.Substring($x2e + 1)
    }
    # 0 = naizmjenicni red (i linije, jer neki programi primijene samo prvo ispunjeno pravilo), 1 = samo linije
    $bx = $(if ($look.Linije -eq 'MREZA') { '<border><left style="thin">' + $g + '</left><right style="thin">' + $g + '</right><top style="thin">' + $g + '</top><bottom style="thin">' + $g + '</bottom></border>' }
            elseif ($look.Linije -eq 'REDOVI') { '<border><bottom style="thin">' + $g + '</bottom></border>' } else { '' })
    $dZebra = '<dxf><fill><patternFill patternType="solid"><bgColor rgb="' + (& $hx $look.ZebraBg) + '"/></patternFill></fill>' + $bx + '</dxf>'
    $dLine = '<dxf>' + $(if ($bx) { $bx } else { '<border/>' }) + '</dxf>'
    $st = $st.Replace('</cellStyles>', '</cellStyles><dxfs count="2">' + $dZebra + $dLine + '</dxfs>')
    $parts['xl/styles.xml'] = $st
    $grpRx = New-Object System.Text.RegularExpressions.Regex((' s="(' + ((3..(2 + 3 * [Math]::Max(1, $nPal))) -join '|') + ')"'))
    foreach ($k in @($parts.Keys)) {
        if ($k -notlike 'xl/worksheets/sheet*.xml') { continue }
        $x = [string]$parts[$k]
        $m = [regex]::Match($x, '<autoFilter ref="A(\d+):([A-Z]+)(\d+)"/>')
        if (-not $m.Success) { continue }
        $h0 = [int]$m.Groups[1].Value; $hN = [int]$m.Groups[3].Value
        if ($look.Gustina -eq 'PROZRACNO') { $x = $x.Replace('<sheetFormatPr defaultRowHeight="15"/>', '<sheetFormatPr defaultRowHeight="20" customHeight="1"/>') }
        if ($hN -le $h0) { $parts[$k] = $x; continue }
        $cf = ''; $pri = 1
        if ($look.Zebra -and -not $grpRx.IsMatch($x)) { $cf += '<cfRule type="expression" dxfId="0" priority="' + $pri + '"><formula>MOD(ROW()-' + $h0 + ',2)=0</formula></cfRule>'; $pri++ }
        if ($look.Linije -ne 'BEZ') { $cf += '<cfRule type="expression" dxfId="1" priority="' + $pri + '"><formula>TRUE</formula></cfRule>' }
        if ($cf) {
            $cfx = '<conditionalFormatting sqref="A' + ($h0 + 1) + ':' + $m.Groups[2].Value + $hN + '">' + $cf + '</conditionalFormatting>'
            $i = $x.IndexOf('<drawing '); if ($i -lt 0) { $i = $x.LastIndexOf('</worksheet>') }
            if ($i -gt 0) { $x = $x.Substring(0, $i) + $cfx + $x.Substring($i) }
        }
        $parts[$k] = $x
    }
}
# Cer IT: izgled tabela iz config.ini (Podesavanja - Izgled tabela; prozori za mejl i izvoz)
$TblLook = Get-TblLook $TblIni.Tema $TblIni.Zag $(if ($TblIni.Zebra) { $TblIni.Zebra } else { $null }) $TblIni.Lin $TblIni.Gust
$FirmHead = $null                                                             # 3.74.0: zaglavlje firme (Write-Xlsx / Write-CerPdf; izvjestaji ga postavljaju na serveru)
# ---------- 3.72.0: izbor izgleda tabele (Excel i PDF) - Podesavanja, izvoz, mejl, pravila izvjestaja ----------
# Krugovi tema (prvi = Kao ranije), Zaglavlje, Linije i Naizmjenicno osjenceni redovi; -Simple: samo teme i zaglavlje (PDF ispis
# ima svoje opcije redova i linija); -Preview: mala tabela ispod izbora. $onChange (bez parametara) poslije svake promjene.
# Kontroler: @{ Root; Tema ('' = kao ranije); Zag; Zebra; Lin; ... } - Get-CerTblPickLook / Set-CerTblPick.
function Get-CerTblSwatchTemplate([bool]$anim) {
    $key = $(if ($anim) { 'A' } else { 'N' })
    if ($null -eq $state.TblSwTpl) { $state.TblSwTpl = @{} }
    if ($state.TblSwTpl.ContainsKey($key)) { return $state.TblSwTpl[$key] }
    $sc = { param($to) "<DoubleAnimation Storyboard.TargetName=""Root"" Storyboard.TargetProperty=""(UIElement.RenderTransform).(ScaleTransform.ScaleX)"" To=""$to"" Duration=""0:0:0.12""/>" +
                       "<DoubleAnimation Storyboard.TargetName=""Root"" Storyboard.TargetProperty=""(UIElement.RenderTransform).(ScaleTransform.ScaleY)"" To=""$to"" Duration=""0:0:0.12""/>" }
    $trg = $(if ($anim) { "<Trigger Property=""IsMouseOver"" Value=""True""><Trigger.EnterActions><BeginStoryboard><Storyboard>$(& $sc '1.15')</Storyboard></BeginStoryboard></Trigger.EnterActions>" +
                          "<Trigger.ExitActions><BeginStoryboard><Storyboard>$(& $sc '1')</Storyboard></BeginStoryboard></Trigger.ExitActions></Trigger>" }
           else { '<Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Fill" Property="Opacity" Value="0.85"/></Trigger>' })
    $x = '<ControlTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" TargetType="Button">' +
         '<Grid x:Name="Root" Background="Transparent" RenderTransformOrigin="0.5,0.5"><Grid.RenderTransform><ScaleTransform ScaleX="1" ScaleY="1"/></Grid.RenderTransform>' +
         '<Ellipse x:Name="Ring" Width="28" Height="28" HorizontalAlignment="Center" VerticalAlignment="Center" Stroke="{TemplateBinding BorderBrush}" StrokeThickness="2"/>' +
         '<Ellipse x:Name="Fill" Width="20" Height="20" HorizontalAlignment="Center" VerticalAlignment="Center" Fill="{TemplateBinding Background}"/>' +
         '<ContentPresenter HorizontalAlignment="Center" VerticalAlignment="Center"/></Grid>' +
         '<ControlTemplate.Triggers>' + $trg + '<Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Ring" Property="StrokeDashArray" Value="2 1.5"/></Trigger></ControlTemplate.Triggers></ControlTemplate>'
    $t = [System.Windows.Markup.XamlReader]::Parse($x)
    $state.TblSwTpl[$key] = $t
    return $t
}
function New-CerBrush([string]$hex) { $b = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($hex)); $b.Freeze(); return $b }
# 3.74.0: gotovi stilovi (zaglavlje, naizmjenicni redovi, linije, gustina) - boja ostaje izabrana
$TblPresets = [ordered]@{
    KLASICAN  = @{ Name = 'Klasičan';  Zag = 'PUNO';     Zebra = $true;  Lin = 'BEZ';    Gust = 'NORMALNO' }
    MODERAN   = @{ Name = 'Moderan';   Zag = 'SVIJETLO'; Zebra = $true;  Lin = 'REDOVI'; Gust = 'NORMALNO' }
    MINIMALAN = @{ Name = 'Minimalan'; Zag = 'LINIJA';   Zebra = $false; Lin = 'REDOVI'; Gust = 'NORMALNO' }
    TAMNI     = @{ Name = 'Tamni';     Zag = 'TAMNO';    Zebra = $true;  Lin = 'REDOVI'; Gust = 'NORMALNO' }
    OKVIR     = @{ Name = 'Okvir';     Zag = 'OKVIR';    Zebra = $false; Lin = 'MREZA';  Gust = 'NORMALNO' }
    MREZA     = @{ Name = 'Mreža';     Zag = 'PUNO';     Zebra = $false; Lin = 'MREZA';  Gust = 'NORMALNO' }
    STAMPA    = @{ Name = 'Za štampu'; Zag = 'SIVO';     Zebra = $false; Lin = 'MREZA';  Gust = 'ZBIJENO' }
    PROZRACAN = @{ Name = 'Prozračan'; Zag = 'SVIJETLO'; Zebra = $true;  Lin = 'BEZ';    Gust = 'PROZRACNO' }
}
function New-CerTblPicker($hostPanel, [scriptblock]$onChange, [switch]$Simple, [switch]$Preview) {
    $c = @{ Tema = ''; Zag = 'PUNO'; Zebra = $true; Lin = 'BEZ'; Gust = 'NORMALNO'; OnChange = $onChange; Sw = [ordered]@{}; Tiles = [ordered]@{}; Busy = $false; Simple = [bool]$Simple; Prev = $null }
    $root = New-Object System.Windows.Controls.StackPanel
    $c.Root = $root
    $lbl = {
        param([string]$t, [double]$top)
        $x = New-Object System.Windows.Controls.TextBlock; $x.Text = $t; $x.FontSize = 12; $x.Margin = [System.Windows.Thickness]::new(0, $top, 0, 6)
        $x.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush'); return $x
    }
    $anim = Test-CerAnimOn
    if (-not $Simple) {
        # gotovi stilovi: plocice sa malom tabelom u izabranoj boji
        [void]$root.Children.Add((& $lbl 'Gotovi stilovi' 0))
        $tw = New-Object System.Windows.Controls.WrapPanel
        foreach ($k in @($TblPresets.Keys)) {
            $b = New-Object System.Windows.Controls.Button
            $b.Width = 96; $b.Margin = [System.Windows.Thickness]::new(0, 0, 6, 6); $b.Padding = [System.Windows.Thickness]::new(0)
            $b.Cursor = [System.Windows.Input.Cursors]::Hand; $b.ToolTip = $TblPresets[$k].Name; $b.Focusable = $true
            $b.Template = Get-CerTblTileTemplate $anim
            $b.Tag = @{ C = $c; K = $k }
            $b.Add_Click({ param($s, $e) $cc = $s.Tag.C; $pr = $TblPresets[[string]$s.Tag.K]
                if (-not $cc.Tema) { $cc.Tema = 'CEROVO' }
                $cc.Zag = $pr.Zag; $cc.Zebra = $pr.Zebra; $cc.Lin = $pr.Lin; $cc.Gust = $pr.Gust
                Update-CerTblPick $cc; Invoke-CerTblPickChanged $cc })
            $c.Tiles[$k] = $b
            [void]$tw.Children.Add($b)
        }
        [void]$root.Children.Add($tw)
        [void]$root.Children.Add((& $lbl 'Boja' 6))
    }
    $wp = New-Object System.Windows.Controls.WrapPanel
    $tpl = Get-CerTblSwatchTemplate $anim
    foreach ($k in @(@('') + @($TblThemes.Keys))) {
        $b = New-Object System.Windows.Controls.Button
        $b.Template = $tpl; $b.Width = 30; $b.Height = 30; $b.MinWidth = 0; $b.MinHeight = 0; $b.Margin = [System.Windows.Thickness]::new(0, 0, 3, 3)      # 4.3.0: bez MinHeight stila dugmeta (bila su jaja)
        $b.Cursor = [System.Windows.Input.Cursors]::Hand; $b.BorderBrush = [System.Windows.Media.Brushes]::Transparent
        if ($k) { $b.Background = New-CerBrush $TblThemes[$k].Base; $b.ToolTip = $TblThemes[$k].Name }
        else {
            $g = New-Object System.Windows.Media.LinearGradientBrush
            $g.StartPoint = [System.Windows.Point]::new(0, 0); $g.EndPoint = [System.Windows.Point]::new(1, 1)
            foreach ($s in @(@('#F7931D', 0.0), @('#F7931D', 0.5), @('#C9D0D6', 0.5), @('#C9D0D6', 1.0))) { [void]$g.GradientStops.Add((New-Object System.Windows.Media.GradientStop ([System.Windows.Media.ColorConverter]::ConvertFromString($s[0])), $s[1])) }
            $g.Freeze(); $b.Background = $g
            $b.ToolTip = 'Kao ranije: narandžasto zaglavlje u Excelu, sivo u PDF-u'
        }
        $b.Tag = @{ C = $c; K = $k }
        $b.Add_Click({ param($s, $e) $cc = $s.Tag.C; $cc.Tema = [string]$s.Tag.K; Update-CerTblPick $cc; Invoke-CerTblPickChanged $cc })
        $c.Sw[$k] = $b
        [void]$wp.Children.Add($b)
    }
    [void]$root.Children.Add($wp)
    $nm = New-Object System.Windows.Controls.TextBlock
    $nm.FontSize = 11.5; $nm.Margin = [System.Windows.Thickness]::new(2, 2, 0, 8); $nm.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    $c.NameTb = $nm; [void]$root.Children.Add($nm)
    $grid = New-Object System.Windows.Controls.Grid
    foreach ($wd in @(1, 0, 1)) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = $(if ($wd -eq 0) { [System.Windows.GridLength]::new(12) } else { [System.Windows.GridLength]::new(1, [System.Windows.GridUnitType]::Star) }); [void]$grid.ColumnDefinitions.Add($cd) }
    foreach ($i in 0, 1) { $rd = New-Object System.Windows.Controls.RowDefinition; $rd.Height = [System.Windows.GridLength]::Auto; [void]$grid.RowDefinitions.Add($rd) }
    $mk = {
        param([string]$label, $items, [int]$col, [int]$row)
        $sp = New-Object System.Windows.Controls.StackPanel
        if ($row -gt 0) { $sp.Margin = [System.Windows.Thickness]::new(0, 10, 0, 0) }
        $lb = New-Object System.Windows.Controls.TextBlock; $lb.Text = $label; $lb.FontSize = 12; $lb.Margin = [System.Windows.Thickness]::new(0, 0, 0, 4)
        $lb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $cb = New-Object System.Windows.Controls.ComboBox; $cb.Height = 32
        foreach ($k in @($items.Keys)) { $it = New-Object System.Windows.Controls.ComboBoxItem; $it.Content = $items[$k]; $it.Tag = $k; [void]$cb.Items.Add($it) }
        [void]$sp.Children.Add($lb); [void]$sp.Children.Add($cb)
        [System.Windows.Controls.Grid]::SetColumn($sp, $col); [System.Windows.Controls.Grid]::SetRow($sp, $row); [void]$grid.Children.Add($sp)
        return $cb
    }
    $c.ZagCb = & $mk 'Zaglavlje kolona' $TblHeads 0 0
    $c.LinCb = & $mk 'Linije' $TblGrids 2 0
    $c.GustCb = & $mk 'Gustina redova' $TblDens 0 1
    if ($Simple) { $c.LinCb.Parent.Visibility = 'Collapsed'; $c.GustCb.Parent.Visibility = 'Collapsed'; [System.Windows.Controls.Grid]::SetColumnSpan($c.ZagCb.Parent, 3) }
    foreach ($cb in @($c.ZagCb, $c.LinCb, $c.GustCb)) {
        $cb.Tag = $c
        $cb.Add_SelectionChanged({ param($s, $e) $cc = $s.Tag; if ($cc.Busy -or $null -eq $s.SelectedItem) { return }
            $v = [string]$s.SelectedItem.Tag
            if ([object]::ReferenceEquals($s, $cc.ZagCb)) { $cc.Zag = $v } elseif ([object]::ReferenceEquals($s, $cc.LinCb)) { $cc.Lin = $v } else { $cc.Gust = $v }
            Update-CerTblPick $cc; Invoke-CerTblPickChanged $cc })
    }
    $zb = New-Object System.Windows.Controls.CheckBox
    $zb.Content = 'Naizmjenično osjenčeni redovi'; $zb.Margin = [System.Windows.Thickness]::new(0, 10, 0, 6); $zb.Tag = $c; $zb.VerticalAlignment = 'Bottom'
    try { $zb.Style = $hostPanel.FindResource('SwitchCheck') } catch { }
    $zb.Add_Click({ param($s, $e) $cc = $s.Tag; $cc.Zebra = ($s.IsChecked -eq $true); Update-CerTblPick $cc; Invoke-CerTblPickChanged $cc })
    $c.ZebraCb = $zb
    if (-not $Simple) { [System.Windows.Controls.Grid]::SetColumn($zb, 2); [System.Windows.Controls.Grid]::SetRow($zb, 1); [void]$grid.Children.Add($zb) }
    [void]$root.Children.Add($grid)
    if ($Preview) {
        $pv = New-Object System.Windows.Controls.Border
        $pv.Margin = [System.Windows.Thickness]::new(0, 12, 0, 0); $pv.CornerRadius = [System.Windows.CornerRadius]::new(6); $pv.BorderThickness = [System.Windows.Thickness]::new(1)
        $pv.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush'); $pv.Background = New-CerBrush '#FFFFFF'; $pv.ClipToBounds = $true
        $pv.MaxWidth = 460; $pv.HorizontalAlignment = 'Left'
        $c.Prev = $pv; [void]$root.Children.Add($pv)
    }
    [void]$hostPanel.Children.Add($root)
    Update-CerTblPick $c
    return $c
}
# plocica gotovog stila: zaobljen okvir (izabrana = akcent), mala tabela i naziv
function Get-CerTblTileTemplate([bool]$anim) {
    $key = $(if ($anim) { 'TA' } else { 'TN' })
    if ($null -eq $state.TblSwTpl) { $state.TblSwTpl = @{} }
    if ($state.TblSwTpl.ContainsKey($key)) { return $state.TblSwTpl[$key] }
    $sc = { param($to) "<DoubleAnimation Storyboard.TargetName=""Root"" Storyboard.TargetProperty=""(UIElement.RenderTransform).(ScaleTransform.ScaleX)"" To=""$to"" Duration=""0:0:0.14""><DoubleAnimation.EasingFunction><CubicEase EasingMode=""EaseOut""/></DoubleAnimation.EasingFunction></DoubleAnimation>" +
                       "<DoubleAnimation Storyboard.TargetName=""Root"" Storyboard.TargetProperty=""(UIElement.RenderTransform).(ScaleTransform.ScaleY)"" To=""$to"" Duration=""0:0:0.14""><DoubleAnimation.EasingFunction><CubicEase EasingMode=""EaseOut""/></DoubleAnimation.EasingFunction></DoubleAnimation>" }
    $trg = '<Trigger Property="IsMouseOver" Value="True"><Setter TargetName="Bd" Property="Background" Value="{DynamicResource ControlHoverBrush}"/></Trigger>'
    if ($anim) { $trg += "<Trigger Property=""IsMouseOver"" Value=""True""><Trigger.EnterActions><BeginStoryboard><Storyboard>$(& $sc '1.04')</Storyboard></BeginStoryboard></Trigger.EnterActions><Trigger.ExitActions><BeginStoryboard><Storyboard>$(& $sc '1')</Storyboard></BeginStoryboard></Trigger.ExitActions></Trigger>" }
    $x = '<ControlTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" TargetType="Button">' +
         '<Grid x:Name="Root" RenderTransformOrigin="0.5,0.5"><Grid.RenderTransform><ScaleTransform ScaleX="1" ScaleY="1"/></Grid.RenderTransform>' +
         '<Border x:Name="Bd" CornerRadius="8" Padding="6,6,6,4" Background="Transparent" BorderThickness="{TemplateBinding BorderThickness}" BorderBrush="{TemplateBinding BorderBrush}">' +
         '<ContentPresenter/></Border></Grid>' +
         '<ControlTemplate.Triggers>' + $trg + '<Trigger Property="IsKeyboardFocused" Value="True"><Setter TargetName="Bd" Property="BorderBrush" Value="{DynamicResource AccentBrush}"/></Trigger></ControlTemplate.Triggers></ControlTemplate>'
    $t = [System.Windows.Markup.XamlReader]::Parse($x)
    $state.TblSwTpl[$key] = $t
    return $t
}
function Invoke-CerTblPickChanged($c) { if ($c.Busy -or $null -eq $c.OnChange) { return }; try { & $c.OnChange } catch { Write-AuditLog "IZGLED TABELE: $($_.Exception.Message)" } }
function Set-CerTblPick($c, $look) {
    if ($null -eq $c) { return }
    if ($null -eq $look) { $c.Tema = '' }
    else { $c.Tema = [string]$look.Tema; $c.Zag = [string]$look.Zaglavlje; $c.Zebra = [bool]$look.Zebra; $c.Lin = [string]$look.Linije; $c.Gust = $(if ($look.Gustina) { [string]$look.Gustina } else { 'NORMALNO' }) }
    Update-CerTblPick $c
}
function Get-CerTblPickLook($c) {
    if ($null -eq $c -or -not $c.Tema) { return $null }
    $z = $(if ($c.Simple -and $null -ne $TblLook) { $TblLook.Zebra } else { $c.Zebra })
    $l = $(if ($c.Simple -and $null -ne $TblLook) { $TblLook.Linije } else { $c.Lin })
    $g = $(if ($c.Simple -and $null -ne $TblLook) { $TblLook.Gustina } elseif ($c.Simple) { 'NORMALNO' } else { $c.Gust })
    return (Get-TblLook $c.Tema $c.Zag $(if ($z) { '1' } else { '0' }) $l $g)
}
# izgled kontrola prema izboru: oznaka izabrane teme i stila, naziv, polja (bez teme su iskljucena), plocice i mali pregled
function Update-CerTblPick($c) {
    $c.Busy = $true
    try {
        foreach ($k in @($c.Sw.Keys)) {
            $b = $c.Sw[$k]; $sel = ([string]$k -eq [string]$c.Tema)
            if ($sel) {
                $b.SetResourceReference([System.Windows.Controls.Control]::BorderBrushProperty, 'TextBrush')
                $t = New-Object System.Windows.Controls.TextBlock; $t.Text = [string][char]0xE73E; $t.FontSize = 11; $t.IsHitTestVisible = $false
                $t.SetResourceReference([System.Windows.Controls.TextBlock]::FontFamilyProperty, 'IconFont'); $t.Foreground = New-CerBrush $(if ($k) { '#FFFFFF' } else { '#1F2328' })
                $b.Content = $t
            } else { $b.BorderBrush = [System.Windows.Media.Brushes]::Transparent; $b.Content = $null }
        }
        $on = [bool]$c.Tema
        $pn = ''
        foreach ($k in @($c.Tiles.Keys)) {
            $pr = $TblPresets[$k]
            $sel = $on -and $pr.Zag -eq $c.Zag -and [bool]$pr.Zebra -eq [bool]$c.Zebra -and $pr.Lin -eq $c.Lin -and $pr.Gust -eq $c.Gust
            if ($sel) { $pn = $pr.Name }
            $b = $c.Tiles[$k]
            $b.BorderThickness = [System.Windows.Thickness]::new($(if ($sel) { 2 } else { 1 }))
            if ($sel) { $b.SetResourceReference([System.Windows.Controls.Control]::BorderBrushProperty, 'AccentBrush') } else { $b.SetResourceReference([System.Windows.Controls.Control]::BorderBrushProperty, 'CardStrokeBrush') }
            $lk = Get-TblLook $(if ($on) { $c.Tema } else { 'CEROVO' }) $pr.Zag $(if ($pr.Zebra) { '1' } else { '0' }) $pr.Lin $pr.Gust
            $sp = New-Object System.Windows.Controls.StackPanel
            $card = New-Object System.Windows.Controls.Border
            $card.Background = New-CerBrush '#FFFFFF'; $card.CornerRadius = [System.Windows.CornerRadius]::new(4); $card.ClipToBounds = $true
            $card.BorderThickness = [System.Windows.Thickness]::new(1); $card.BorderBrush = New-CerBrush '#E3E7EB'; $card.IsHitTestVisible = $false
            $card.Child = New-CerTblMiniPreview $lk -Tiny
            [void]$sp.Children.Add($card)
            $tt = New-Object System.Windows.Controls.TextBlock; $tt.Text = $pr.Name; $tt.FontSize = 11; $tt.Margin = [System.Windows.Thickness]::new(0, 4, 0, 0); $tt.HorizontalAlignment = 'Center'
            $tt.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'TextBrush')
            if ($sel) { $tt.FontWeight = 'SemiBold' }
            [void]$sp.Children.Add($tt)
            $b.Content = $sp
        }
        $c.NameTb.Text = $(if ($on) { $TblThemes[$c.Tema].Name + $(if ($pn) { '  ·  stil ' + $pn } else { '  ·  svoj stil' }) } else { 'Kao ranije (narandžasto zaglavlje u Excelu, sivo u PDF-u) - izaberi boju ili gotov stil' })
        foreach ($cb in @($c.ZagCb, $c.LinCb, $c.GustCb)) {
            $want = $(if ([object]::ReferenceEquals($cb, $c.ZagCb)) { $c.Zag } elseif ([object]::ReferenceEquals($cb, $c.LinCb)) { $c.Lin } else { $c.Gust })
            $cb.SelectedItem = @($cb.Items | Where-Object { [string]$_.Tag -eq $want }) | Select-Object -First 1
            $cb.IsEnabled = $on
        }
        $c.ZebraCb.IsChecked = [bool]$c.Zebra; $c.ZebraCb.IsEnabled = $on
        if ($null -ne $c.Prev) { $c.Prev.Child = New-CerTblMiniPreview (Get-CerTblPickLook $c) }
    } finally { $c.Busy = $false }
}
# mala tabela (4 reda) u izabranom izgledu; bez izgleda: zaglavlje kao u Excelu do sada. -Tiny: plocica gotovog stila (trake umjesto teksta)
function New-CerTblMiniPreview($look, [switch]$Tiny) {
    $sp = New-Object System.Windows.Controls.StackPanel
    $rows = @(@('Ident', 'Naziv', 'Zaliha'), @('410221', 'Artikal 1', '12'), @('410222', 'Artikal 2', '5'), @('410223', 'Artikal 3', '8'), @('410224', 'Artikal 4', '3'))
    $nR = $(if ($Tiny) { 4 } else { $rows.Count })
    $gs = $(if ($null -ne $look) { [string]$look.Gustina } else { 'NORMALNO' })
    $rh = $(if ($Tiny) { switch ($gs) { 'ZBIJENO' { 7 } 'PROZRACNO' { 11 } default { 9 } } } else { switch ($gs) { 'ZBIJENO' { 17 } 'PROZRACNO' { 25 } default { 20 } } })
    for ($i = 0; $i -lt $nR; $i++) {
        $b = New-Object System.Windows.Controls.Border
        $g = New-Object System.Windows.Controls.Grid
        foreach ($wd in @(1, 2, 1)) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = [System.Windows.GridLength]::new($wd, [System.Windows.GridUnitType]::Star); [void]$g.ColumnDefinitions.Add($cd) }
        $head = ($i -eq 0)
        $bg = '#FFFFFF'; $fg = '#1F2328'; $ln = '#E6E6E6'; $lw = 1.0
        if ($head) {
            if ($null -eq $look) { $bg = '#F7931D' } else { $bg = $(if ($look.HeadBg) { $look.HeadBg } else { '#FFFFFF' }); $fg = $look.HeadFg; $ln = $look.HeadLine; $lw = $(if ($look.HeadLineW -ge 1.5) { 2.0 } else { 1.0 }) }
        } elseif ($null -ne $look) {
            if ($look.Zebra -and $i % 2 -eq 0) { $bg = $look.ZebraBg }
            $ln = $(if ($look.Linije -eq 'BEZ') { $bg } else { $look.Grid })
        }
        $b.Height = $(if ($head) { $(if ($Tiny) { 11 } else { 24 }) } else { $rh }); $b.Background = New-CerBrush $bg; $b.BorderBrush = New-CerBrush $ln
        $b.BorderThickness = [System.Windows.Thickness]::new(0, 0, 0, $(if ($Tiny -and -not $head) { 0.6 } else { $lw }))
        if ($head -and $null -ne $look -and $look.HeadBox) { $b.BorderThickness = [System.Windows.Thickness]::new(1, 1, 1, $lw) }
        for ($j = 0; $j -lt 3; $j++) {
            $cell = New-Object System.Windows.Controls.Border
            $vl = $(if ($null -ne $look -and $head -and $look.HeadBox) { $look.HeadLine } elseif ($null -ne $look -and $look.Linije -eq 'MREZA') { $look.Grid } else { $null })
            if ($null -ne $vl -and $j -lt 2) { $cell.BorderBrush = New-CerBrush $vl; $cell.BorderThickness = [System.Windows.Thickness]::new(0, 0, $(if ($Tiny) { 0.6 } else { 1 }), 0) }
            if ($Tiny) {
                $bar = New-Object System.Windows.Shapes.Rectangle
                $bar.Height = $(if ($head) { 3.5 } else { 2.5 }); $bar.RadiusX = 1; $bar.RadiusY = 1; $bar.Margin = [System.Windows.Thickness]::new(3, 0, 3, 0)
                $bar.Fill = New-CerBrush $(if ($head) { $fg } else { '#9AA4AE' }); $bar.Opacity = $(if ($head) { 0.9 } else { 0.7 })
                $bar.Width = $(if ($j -eq 1) { 26 } elseif ($j -eq 2) { 8 } else { 12 }); $bar.HorizontalAlignment = $(if ($j -eq 2) { 'Right' } else { 'Left' }); $bar.VerticalAlignment = 'Center'
                $cell.Child = $bar
            } else {
                $t = New-Object System.Windows.Controls.TextBlock
                $t.Text = $rows[$i][$j]; $t.FontSize = $(if ($gs -eq 'ZBIJENO') { 10 } else { 11 }); $t.VerticalAlignment = 'Center'; $t.Margin = [System.Windows.Thickness]::new(8, 0, 8, 0); $t.Foreground = New-CerBrush $fg
                if ($head) { $t.FontWeight = 'SemiBold' }
                if ($j -eq 2) { $t.TextAlignment = 'Right' }
                $cell.Child = $t
            }
            [System.Windows.Controls.Grid]::SetColumn($cell, $j); [void]$g.Children.Add($cell)
        }
        $b.Child = $g
        [void]$sp.Children.Add($b)
    }
    return $sp
}
# izbor iz Podesavanja / prozora za mejl i izvoz vazi za sve tabele iz Cer IT-a (config.ini [Izvoz] Tabela*)
function Save-CerTblPref($c) {
    $lk = Get-CerTblPickLook $c
    if ($c.Simple -and $null -ne $lk -and $null -ne $TblLook) { $lk.Zebra = $TblLook.Zebra; $lk.Linije = $TblLook.Linije; $lk.Gustina = $TblLook.Gustina }
    $script:TblLook = $lk
    $u = [ordered]@{ 'Izvoz/TabelaTema' = $(if ($lk) { $lk.Tema } else { '' }); 'Izvoz/TabelaZaglavlje' = $(if ($lk) { $lk.Zaglavlje } else { '' })
                     'Izvoz/TabelaRedovi' = $(if ($lk -and -not $lk.Zebra) { '0' } else { '' }); 'Izvoz/TabelaLinije' = $(if ($lk -and $lk.Linije -ne 'BEZ') { $lk.Linije } else { '' })
                     'Izvoz/TabelaGustina' = $(if ($lk -and $lk.Gustina -and $lk.Gustina -ne 'NORMALNO') { $lk.Gustina } else { '' }) }
    $ch = [ordered]@{}
    foreach ($k in $u.Keys) { if ([string]$state.IniSaved[$k] -cne [string]$u[$k]) { $ch[$k] = $u[$k] } }
    if ($ch.Count -gt 0 -and (Update-IniFile $IniFile $ch)) { foreach ($k in $ch.Keys) { $state.IniSaved[$k] = $ch[$k] } }
}
# Naziv lista u Excelu: bez [ ] : * ? / \, najvise 31 znak, jedinstven ($used: vec upotrijebljeni nazivi malim slovima; 3.31.0 / 1.18.0)
function Get-XlsxSheetName([string]$name, $used) {
    $n = ($name -replace '[\[\]:\*\?/\\]', ' ' -replace '\s+', ' ').Trim().Trim("'").Trim()
    if (-not $n) { $n = 'Grupa' }
    if ($n.Length -gt 31) { $n = $n.Substring(0, 31).Trim() }
    $base = $n; $i = 2
    while ($used.ContainsKey($n.ToLower())) {
        $suf = " ($i)"
        $n = $base.Substring(0, [Math]::Min($base.Length, 31 - $suf.Length)).Trim() + $suf
        $i++
    }
    $used[$n.ToLower()] = 1
    return $n
}
# Slika za Excel (3.37.0): JPG iz kesa smanjen na najvise $maxPx px (bez povecavanja) -> @{ Bytes; W; H }; $null = nema / ne moze
function Get-XlsxPicBytes([string]$file, [int]$maxPx) {
    if (-not [System.IO.File]::Exists($file)) { return $null }
    Add-Type -AssemblyName System.Drawing
    try {
        $raw = [System.IO.File]::ReadAllBytes($file)
        $ms = New-Object System.IO.MemoryStream(, $raw)
        try {
            $src = [System.Drawing.Image]::FromStream($ms, $false, $false)
            try {
                $sc = [Math]::Min(1.0, [Math]::Min($maxPx / [double]$src.Width, $maxPx / [double]$src.Height))
                if ($sc -ge 0.999) { return @{ Bytes = $raw; W = $src.Width; H = $src.Height } }          # vec je dovoljno mala
                $w = [Math]::Max(1, [int][Math]::Round($src.Width * $sc)); $h = [Math]::Max(1, [int][Math]::Round($src.Height * $sc))
                $bmp = New-Object System.Drawing.Bitmap($w, $h)
                try {
                    $g = [System.Drawing.Graphics]::FromImage($bmp)
                    $ia = New-Object System.Drawing.Imaging.ImageAttributes
                    try {
                        $g.Clear([System.Drawing.Color]::White)
                        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
                        $g.PixelOffsetMode = [System.Drawing.Drawing2D.PixelOffsetMode]::HighQuality
                        $ia.SetWrapMode([System.Drawing.Drawing2D.WrapMode]::TileFlipXY)
                        $g.DrawImage($src, (New-Object System.Drawing.Rectangle(0, 0, $w, $h)), 0, 0, $src.Width, $src.Height, [System.Drawing.GraphicsUnit]::Pixel, $ia)
                    } finally { $ia.Dispose(); $g.Dispose() }
                    $codec = @([System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' })[0]
                    $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
                    $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]85)
                    $out = New-Object System.IO.MemoryStream
                    try { $bmp.Save($out, $codec, $ep); return @{ Bytes = $out.ToArray(); W = $w; H = $h } } finally { $out.Dispose() }
                } finally { $bmp.Dispose() }
            } finally { $src.Dispose() }
        } finally { $ms.Dispose() }
    } catch { return $null }
}
# $pics (3.37.0, opciono): slike artikala - celija sa oznakom [char]1 + 'IMG:' + kljuc dobija sliku iz $pics.Files[kljuc]
# (JPG iz kesa) ili $pics.Data[kljuc] (@{ Bytes; W; H }, skripta 1.21.0), u kvadratu $pics.Px px (visina reda i sirina kolone
# prema tome); slika se pomjera i sortira sa celijom. Isti kod je u Posalji-Izvjestaje.ps1 (1.22.0).
function Write-Xlsx([string]$path, [string]$sheetName, [string[]]$headers, $rows, $layout = $null, $extra = $null, $pics = $null) {
    Add-Type -AssemblyName System.IO.Compression
    $picMark = [string][char]1 + 'IMG:'
    $picPx = 0
    if ($null -ne $pics -and [int]$pics.Px -gt 0) { $picPx = [int]$pics.Px }
    $picColW = [int][Math]::Ceiling(($picPx + 14) / 7.0)                  # sirina kolone sa slikom (znakova; ~7 px po znaku)
    $picRowPt = ($picPx + 10) * 0.75                                      # visina reda sa slikom (pt)
    $inv  = [System.Globalization.CultureInfo]::InvariantCulture
    $akcCul = [System.Globalization.CultureInfo]::CurrentCulture         # cijena sa akcijom (tekst u celiji): format kao Excel na racunaru
    $utf8 = New-Object System.Text.UTF8Encoding($false)

    $sheetName = ($sheetName -replace '[\[\]:\*\?/\\]', ' ').Trim()
    if (-not $sheetName) { $sheetName = 'Podaci' }
    if ($sheetName.Length -gt 31) { $sheetName = $sheetName.Substring(0, 31) }

    $nCol = $headers.Count
    $lastCol = Get-XlsxColName ($nCol - 1)
    $colNames = New-Object 'string[]' $nCol
    for ($c = 0; $c -lt $nCol; $c++) { $colNames[$c] = Get-XlsxColName $c }
    $nsMain = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $nsRel  = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $head   = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'

    # listovi sa podacima: jedan (obicna tabela, grupe u bojama) ili po jedan za svaku grupu - kartice (Cer IT 3.31.0 / skripta 1.18.0);
    # vise od 100 grupa na posebnim listovima nije pregledno - tada su grupe u bojama na jednom listu
    $groupsOk = ($null -ne $layout -and @($layout.Groups).Count -gt 0)
    $XlsxPalette = Get-TblGroupPal $TblLook                                     # 4.3.0 / 1.40.0: boje grupa (lokalno; tema ako je izabrano Grupe)
    $tabTheme = $(if ($null -ne $TblLook -and $TblLook.Grupe) { 'FF' + ([string]$TblLook.Base).TrimStart('#').ToUpperInvariant() } else { '' })
    $specs = New-Object System.Collections.ArrayList
    if ($groupsOk -and $layout.Sheets -and @($layout.Groups).Count -le 100) {
        $used = @{ 'sumarno' = 1; 'analitika' = 1; 'history' = 1 }
        $gi = 0
        foreach ($grp in $layout.Groups) {
            $lines = New-Object System.Collections.ArrayList
            foreach ($vals in $grp.Rows) { [void]$lines.Add(@{ Kind = 'data'; Vals = $vals; Pal = -1 }) }
            $nm = [string]$grp.Key
            if (-not $nm) { $nm = [string]$grp.Title }
            [void]$specs.Add(@{ Name = (Get-XlsxSheetName $nm $used); Lines = $lines; Tab = $(if ($tabTheme) { $tabTheme } else { $XlsxPalette[$gi % $XlsxPalette.Count][1] }) })
            $gi++
        }
    } else {
        # redovi: data (Pal -1 = bez boje), title (naslov grupe), gap (prazan red)
        $lines = New-Object System.Collections.ArrayList
        if ($groupsOk) {
            $gap = [Math]::Max(1, [Math]::Min(2, [int]$layout.Gap))
            $gi = 0
            foreach ($grp in $layout.Groups) {
                $k = $gi % $XlsxPalette.Count
                if ($gi -gt 0) { for ($i = 0; $i -lt $gap; $i++) { [void]$lines.Add(@{ Kind = 'gap' }) } }
                if ($layout.TitleRow) { [void]$lines.Add(@{ Kind = 'title'; Text = [string]$grp.Title; Pal = $k }) }
                foreach ($vals in $grp.Rows) { [void]$lines.Add(@{ Kind = 'data'; Vals = $vals; Pal = $k }) }
                $gi++
            }
        } else {
            foreach ($vals in $rows) { [void]$lines.Add(@{ Kind = 'data'; Vals = $vals; Pal = -1 }) }
        }
        [void]$specs.Add(@{ Name = $sheetName; Lines = $lines; Tab = $null })
    }

    $sheets = New-Object System.Collections.ArrayList
    $filters = New-Object System.Collections.ArrayList
    foreach ($spec in $specs) {
        $lines = $spec.Lines
        $widths = New-Object 'int[]' $nCol
        $sd = New-Object System.Text.StringBuilder
        [void]$sd.Append('<row r="1">')
        for ($c = 0; $c -lt $nCol; $c++) {
            $widths[$c] = [Math]::Min(60, [Math]::Max(8, $headers[$c].Length + 5))     # +5: dugme filtera
            [void]$sd.Append(('<c r="{0}1" t="inlineStr" s="1"><is><t xml:space="preserve">{1}</t></is></c>' -f $colNames[$c], (ConvertTo-XmlText $headers[$c])))
        }
        [void]$sd.Append('</row>')

        # kolone sa vise redova u celiji (npr. Opis, Proizvodi): sirina po najduzem redu (najvise 100), prelom teksta
        $multiW = New-Object 'int[]' $nCol
        foreach ($ln in $lines) {
            if ($ln.Kind -ne 'data') { continue }
            $vals = $ln.Vals
            for ($c = 0; $c -lt $nCol; $c++) {
                $v = $vals[$c]
                if ($v -is [string] -and $v.IndexOf("`n") -ge 0) {
                    foreach ($l2 in ($v -split "\r?\n")) { if ($l2.Length + 2 -gt $multiW[$c]) { $multiW[$c] = [Math]::Min(100, $l2.Length + 2) } }
                }
            }
        }
        # brzina (Cer IT 3.30.0 / skripta 1.17.0): celije bez -f i bez pomocnih poziva - oko 2x brze
        $rb = New-Object System.Text.StringBuilder
        $anch = New-Object System.Collections.ArrayList                    # slike na listu: @{ R; C; Key }
        $picCols = @{}
        $r = 1
        foreach ($ln in $lines) {
            $r++
            if ($ln.Kind -eq 'gap') { continue }
            if ($ln.Kind -eq 'title') {
                $st = 5 + 3 * $ln.Pal
                [void]$sd.Append('<row r="' + $r + '" ht="20" customHeight="1">')
                [void]$sd.Append(('<c r="{0}" t="inlineStr" s="{1}"><is><t xml:space="preserve">{2}</t></is></c>' -f ($colNames[0] + $r), $st, (ConvertTo-XmlText $ln.Text)))
                for ($c = 1; $c -lt $nCol; $c++) { [void]$sd.Append(('<c r="{0}" s="{1}"/>' -f ($colNames[$c] + $r), $st)) }      # boja preko cijelog reda
                [void]$sd.Append('</row>')
                continue
            }
            $pal = $ln.Pal
            $sBase = 0; $sDate = 2; $sAttr = ''
            if ($pal -ge 0) { $sBase = 3 + 3 * $pal; $sDate = 4 + 3 * $pal; $sAttr = ' s="' + $sBase + '"' }
            elseif ($picPx -gt 0) { $sAttr = ' s="0"' }                     # sa slikama: stil 0 izricito (i LibreOffice centrira tekst)
            $vals = $ln.Vals
            [void]$rb.Clear()
            $nl = 1
            $hasPic = $false
            for ($c = 0; $c -lt $nCol; $c++) {
                $v = $vals[$c]
                if ($v -is [string] -and $v.Length -gt 5 -and $v[0] -eq [char]1 -and $v.StartsWith($picMark)) {
                    # slika artikla: celija ostaje prazna (u grupi obojena), slika se postavi preko nje
                    $picCols[$c] = $true
                    if ($picPx -gt 0) { [void]$anch.Add(@{ R = $r; C = $c; Key = $v.Substring($picMark.Length) }); $hasPic = $true }
                    if ($sBase) { [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$sBase + '"/>') }
                    continue
                }
                if ($null -eq $v -or $v -is [System.DBNull]) {
                    if ($sBase) { [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$sBase + '"/>') }      # u grupi: i prazna celija je obojena
                    continue
                }
                $isText = $true
                if ($v -is [string]) { $t = $v.Trim(); if ($t -match '[\x00-\x08\x0B\x0C\x0E-\x1F]') { $t = [regex]::Replace($t, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '') } }
                elseif ($v -is [datetime]) {
                    $isText = $false
                    $dStyle = $sDate
                    if ($pal -lt 0 -and $v.TimeOfDay.Ticks -eq 0) { $dStyle = $XS.DateOnly }      # datum bez vremena (1.13.0)
                    [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$dStyle + '"><v>' + [string]$v.ToOADate().ToString($inv) + '</v></c>')
                    $len = 16; if ($dStyle -eq $XS.DateOnly) { $len = 11 }
                }
                elseif ($v -is [bool]) { if ($v) { $t = 'DA' } else { $t = 'NE' } }
                elseif ($v -is [CerAkcPrice]) {
                    # cijena sa akcijskim popustom (Cer IT 3.42.0 / skripta 1.22.0): stara precrtana (siva, sitnije) i nova crvena, desno
                    $isText = $false
                    $to = $v.Old.ToString('N2', $akcCul); $tn = $v.New.ToString('N2', $akcCul)
                    $sAkc = $XS.AkcR; if ($pal -ge 0) { $sAkc = $XS.AkcR + 1 + $pal }
                    [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" t="inlineStr" s="' + [string]$sAkc + '"><is>' +
                        '<r><rPr><strike/><sz val="9"/><color rgb="FF8C8C8C"/><rFont val="Calibri"/><family val="2"/></rPr><t xml:space="preserve">' + $to + '</t></r>' +
                        '<r><rPr><b/><sz val="11"/><color rgb="FFD32F2F"/><rFont val="Calibri"/><family val="2"/></rPr><t xml:space="preserve">  ' + $tn + '</t></r></is></c>')
                    $len = $to.Length + $tn.Length + 2
                }
                elseif ($v -is [decimal] -or $v -is [int] -or $v -is [double] -or $v -is [long] -or $v -is [int16] -or $v -is [byte] -or $v -is [single]) {
                    $isText = $false
                    $t = ([System.IConvertible]$v).ToString($inv)
                    [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '"' + [string]$sAttr + '><v>' + [string]$t + '</v></c>')
                    $len = $t.Length
                }
                else { $t = ([string]$v).Trim(); if ($t -match '[\x00-\x08\x0B\x0C\x0E-\x1F]') { $t = [regex]::Replace($t, '[\x00-\x08\x0B\x0C\x0E-\x1F]', '') } }
                if ($isText) {
                    if ($t.Length -eq 0) {
                        if ($sBase) { [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$sBase + '"/>') }
                        continue
                    }
                    if ($t.IndexOf("`n") -ge 0) {
                        # vise redova u celiji: prelom teksta, visina reda po broju redova (i dugih redova koji se prelome)
                        $t = $t -replace "\r\n", "`n"
                        [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" s="' + [string]$XS.Wrap + '" t="inlineStr"><is><t xml:space="preserve">' + [System.Security.SecurityElement]::Escape($t) + '</t></is></c>')
                        $cw = [Math]::Max(10, $multiW[$c])
                        $n = 0
                        foreach ($l2 in ($t -split "`n")) { $n += [Math]::Max(1, [int][Math]::Ceiling($l2.Length / [double]($cw - 1))) }
                        if ($n -gt $nl) { $nl = $n }
                        $len = $cw - 2
                    } else {
                        [void]$rb.Append('<c r="' + [string]$colNames[$c] + [string]$r + '" t="inlineStr"' + [string]$sAttr + '><is><t xml:space="preserve">' + [System.Security.SecurityElement]::Escape($t) + '</t></is></c>')
                        $len = $t.Length
                    }
                }
                if ($len + 2 -gt $widths[$c]) { $cap = 60; if ($multiW[$c] -gt 0) { $cap = 100 }; $widths[$c] = [Math]::Min($cap, $len + 2) }
            }
            if ($hasPic) { [void]$sd.Append('<row r="').Append($r).Append('" ht="').Append(([Math]::Max(15 * $nl + 2, $picRowPt)).ToString($inv)).Append('" customHeight="1">') }
            elseif ($nl -gt 1) { [void]$sd.Append('<row r="').Append($r).Append('" ht="').Append(15 * $nl + 2).Append('" customHeight="1">') }
            else { [void]$sd.Append('<row r="').Append($r).Append('">') }
            [void]$sd.Append($rb.ToString()).Append('</row>')
        }
        $nRow = [Math]::Max(1, $r)

        $cols = New-Object System.Text.StringBuilder
        for ($c = 0; $c -lt $nCol; $c++) {
            if ($picCols.ContainsKey($c)) { $widths[$c] = $(if ($picPx -gt 0) { [Math]::Max($picColW, $headers[$c].Length + 3) } else { $headers[$c].Length + 5 }) }
            [void]$cols.Append(('<col min="{0}" max="{0}" width="{1}" customWidth="1"/>' -f ($c + 1), $widths[$c]))
        }
        $range = 'A1:' + $lastCol + $nRow
        $sel = ''
        if ($sheets.Count -eq 0) { $sel = ' tabSelected="1"' }
        $pr = ''
        if ($spec.Tab) { $pr = '<sheetPr><tabColor rgb="' + $spec.Tab + '"/></sheetPr>' }
        [void]$filters.Add(@{ Idx = $sheets.Count; Ref = ("'" + $spec.Name.Replace("'", "''") + "'!" + '$A$1:$' + $lastCol + '$' + $nRow) })
        [void]$sheets.Add(@{ Name = $spec.Name; Xml = ($head +
            '<worksheet xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '">' + $pr +
            '<dimension ref="' + $range + '"/>' +
            '<sheetViews><sheetView' + $sel + ' workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
            '<sheetFormatPr defaultRowHeight="15"/>' +
            '<cols>' + $cols.ToString() + '</cols>' +
            '<sheetData>' + $sd.ToString() + '</sheetData>' +
            '<autoFilter ref="' + $range + '"/>' + $(if ($anch.Count -gt 0) { '<drawing r:id="rId1"/>' } else { '' }) +
            '</worksheet>'); An = $null; Pics = $anch; PicW = $widths })
    }
    # stilovi: 0 obicno, 1 zaglavlje, 2 datum; za svaku boju palete k: 3+3k stavka, 4+3k stavka-datum, 5+3k naslov grupe
    $fills = New-Object System.Text.StringBuilder
    $xfs = New-Object System.Text.StringBuilder
    for ($k = 0; $k -lt $XlsxPalette.Count; $k++) {
        [void]$fills.Append('<fill><patternFill patternType="solid"><fgColor rgb="' + $XlsxPalette[$k][0] + '"/><bgColor indexed="64"/></patternFill></fill>')
        [void]$fills.Append('<fill><patternFill patternType="solid"><fgColor rgb="' + $XlsxPalette[$k][1] + '"/><bgColor indexed="64"/></patternFill></fill>')
        $fl = 3 + 2 * $k; $fs = 4 + 2 * $k
        [void]$xfs.Append('<xf numFmtId="0" fontId="0" fillId="' + $fl + '" borderId="0" xfId="0" applyFill="1"/>')
        [void]$xfs.Append('<xf numFmtId="164" fontId="0" fillId="' + $fl + '" borderId="0" xfId="0" applyNumberFormat="1" applyFill="1"/>')
        [void]$xfs.Append('<xf numFmtId="0" fontId="1" fillId="' + $fs + '" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="center"/></xf>')
    }
    # listovi Sumarno i Analitika po izboru (1.13.0)
    if ($null -ne $extra -and $null -ne $extra.Summary -and @($extra.Summary).Count -gt 0) {
        [void]$sheets.Add(@{ Name = 'Sumarno'; Xml = ($head + (New-XlsxBlocksXml $extra.Summary)); An = $null })
    }
    if ($null -ne $extra -and $null -ne $extra.Analytics -and @($extra.Analytics.Charts).Count + @($extra.Analytics.Kpis).Count -gt 0) {
        $an = New-XlsxAnalytics $extra.Analytics 'Analitika'
        [void]$sheets.Add(@{ Name = 'Analitika'; Xml = ($head + $an.Xml); An = $an })
    }

    $parts = [ordered]@{}
    $ct = New-Object System.Text.StringBuilder
    [void]$ct.Append($head + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
        '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
        '<Default Extension="xml" ContentType="application/xml"/>' +
        '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
        '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>')
    $wbSheets = New-Object System.Text.StringBuilder
    $wbRels = New-Object System.Text.StringBuilder
    $nChart = 0; $nDraw = 0
    $media = @{}; $nMedia = 0
    for ($si = 0; $si -lt $sheets.Count; $si++) {
        $sh = $sheets[$si]; $n = $si + 1
        [void]$ct.Append('<Override PartName="/xl/worksheets/sheet' + $n + '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>')
        [void]$wbSheets.Append('<sheet name="' + (ConvertTo-XmlText $sh.Name) + '" sheetId="' + $n + '" r:id="rId' + $n + '"/>')
        [void]$wbRels.Append('<Relationship Id="rId' + $n + '" Type="' + $nsRel + '/worksheet" Target="worksheets/sheet' + $n + '.xml"/>')
        $parts['xl/worksheets/sheet' + $n + '.xml'] = $sh.Xml
        if ($null -ne $sh.Pics -and $sh.Pics.Count -gt 0) {
            # slike artikala (3.37.0): crtez lista + slike (svaka slika jednom u fajlu, i kad se ponavlja)
            $nDraw++
            [void]$ct.Append('<Override PartName="/xl/drawings/drawing' + $nDraw + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
            $parts['xl/worksheets/_rels/sheet' + $n + '.xml.rels'] = $head +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" Type="' + $nsRel + '/drawing" Target="../drawings/drawing' + $nDraw + '.xml"/></Relationships>'
            $dx = New-Object System.Text.StringBuilder
            $dr = New-Object System.Text.StringBuilder
            $rid = @{}
            $picId = 1
            [void]$dx.Append('<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="' + $nsRel + '">')
            foreach ($an in $sh.Pics) {
                $key = [string]$an.Key
                if (-not $media.ContainsKey($key)) {
                    $f = $null; if ($null -ne $pics.Files) { $f = $pics.Files[$key] }
                    $pd = $null; if ($null -ne $pics.Data) { $pd = $pics.Data[$key] }                 # vec pripremljena slika (server)
                    $media[$key] = $(if ($null -ne $pd) { @{ Bytes = $pd.Bytes; W = $pd.W; H = $pd.H } } elseif ($f) { Get-XlsxPicBytes ([string]$f) ([Math]::Min(400, 2 * $picPx)) } else { $null })
                    if ($null -ne $media[$key]) { $nMedia++; $media[$key].Name = 'image' + $nMedia + '.jpeg'; $parts['xl/media/' + $media[$key].Name] = $media[$key].Bytes }
                }
                $mi = $media[$key]
                if ($null -eq $mi) { continue }
                if (-not $rid.ContainsKey($key)) {
                    $rid[$key] = 'rId' + ($rid.Count + 1)
                    [void]$dr.Append('<Relationship Id="' + $rid[$key] + '" Type="' + $nsRel + '/image" Target="../media/' + $mi.Name + '"/>')
                }
                # slika u kvadratu $picPx (proporcije), na sredini celije; sidro preko dvije tacke iste celije = pomjera se i
                # mijenja velicinu sa celijom (sortiranje i filter u Excelu nose sliku sa redom)
                $sc = [Math]::Min($picPx / [double]$mi.W, $picPx / [double]$mi.H)
                $w = [Math]::Max(1, [int][Math]::Round($mi.W * $sc)); $h = [Math]::Max(1, [int][Math]::Round($mi.H * $sc))
                $cellW = [int]($sh.PicW[$an.C] * 7); $cellH = [int]($picPx + 10)
                $x1 = [Math]::Max(0, [int](($cellW - $w) / 2)); $y1 = [Math]::Max(0, [int](($cellH - $h) / 2))
                $picId++
                $rr = [int]$an.R - 1; $cc = [int]$an.C
                [void]$dx.Append('<xdr:twoCellAnchor editAs="twoCell"><xdr:from><xdr:col>' + $cc + '</xdr:col><xdr:colOff>' + ($x1 * 9525) + '</xdr:colOff><xdr:row>' + $rr + '</xdr:row><xdr:rowOff>' + ($y1 * 9525) + '</xdr:rowOff></xdr:from>' +
                    '<xdr:to><xdr:col>' + $cc + '</xdr:col><xdr:colOff>' + (($x1 + $w) * 9525) + '</xdr:colOff><xdr:row>' + $rr + '</xdr:row><xdr:rowOff>' + (($y1 + $h) * 9525) + '</xdr:rowOff></xdr:to>' +
                    '<xdr:pic><xdr:nvPicPr><xdr:cNvPr id="' + $picId + '" name="Slika ' + $picId + '"/><xdr:cNvPicPr><a:picLocks noChangeAspect="1"/></xdr:cNvPicPr></xdr:nvPicPr>' +
                    '<xdr:blipFill><a:blip r:embed="' + $rid[$key] + '"/><a:stretch><a:fillRect/></a:stretch></xdr:blipFill>' +
                    '<xdr:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + ($w * 9525) + '" cy="' + ($h * 9525) + '"/></a:xfrm><a:prstGeom prst="rect"><a:avLst/></a:prstGeom></xdr:spPr></xdr:pic>' +
                    '<xdr:clientData/></xdr:twoCellAnchor>')
            }
            [void]$dx.Append('</xdr:wsDr>')
            $parts['xl/drawings/drawing' + $nDraw + '.xml'] = $head + $dx.ToString()
            $parts['xl/drawings/_rels/drawing' + $nDraw + '.xml.rels'] = $head +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $dr.ToString() + '</Relationships>'
        }
        if ($null -ne $sh.An -and $sh.An.Charts.Count -gt 0) {
            $nDraw++
            [void]$ct.Append('<Override PartName="/xl/drawings/drawing' + $nDraw + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>')
            $parts['xl/worksheets/_rels/sheet' + $n + '.xml.rels'] = $head +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
                '<Relationship Id="rId1" Type="' + $nsRel + '/drawing" Target="../drawings/drawing' + $nDraw + '.xml"/></Relationships>'
            $dr = New-Object System.Text.StringBuilder
            for ($k = 0; $k -lt $sh.An.Charts.Count; $k++) {
                $nChart++
                [void]$ct.Append('<Override PartName="/xl/charts/chart' + $nChart + '.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>')
                $parts['xl/charts/chart' + $nChart + '.xml'] = $head + $sh.An.Charts[$k]
                [void]$dr.Append('<Relationship Id="rId' + ($k + 1) + '" Type="' + $nsRel + '/chart" Target="../charts/chart' + $nChart + '.xml"/>')
            }
            $parts['xl/drawings/drawing' + $nDraw + '.xml'] = $head + $sh.An.Drawing
            $parts['xl/drawings/_rels/drawing' + $nDraw + '.xml.rels'] = $head +
                '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $dr.ToString() + '</Relationships>'
        }
    }
    if ($nMedia -gt 0) { [void]$ct.Append('<Default Extension="jpeg" ContentType="image/jpeg"/>') }
    [void]$ct.Append('</Types>')
    [void]$wbRels.Append('<Relationship Id="rId' + ($sheets.Count + 1) + '" Type="' + $nsRel + '/styles" Target="styles.xml"/>')
    $parts['[Content_Types].xml'] = $ct.ToString()
    $parts['_rels/.rels'] = $head +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
        '<Relationship Id="rId1" Type="' + $nsRel + '/officeDocument" Target="xl/workbook.xml"/>' +
        '</Relationships>'
    $dn = New-Object System.Text.StringBuilder
    foreach ($fl in $filters) { [void]$dn.Append('<definedName name="_xlnm._FilterDatabase" localSheetId="' + $fl.Idx + '" hidden="1">' + (ConvertTo-XmlText $fl.Ref) + '</definedName>') }
    $parts['xl/workbook.xml'] = $head +
        '<workbook xmlns="' + $nsMain + '" xmlns:r="' + $nsRel + '">' +
        '<sheets>' + $wbSheets.ToString() + '</sheets>' +
        '<definedNames>' + $dn.ToString() + '</definedNames>' +
        '</workbook>'
    $parts['xl/_rels/workbook.xml.rels'] = $head +
        '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' + $wbRels.ToString() + '</Relationships>'
    # stilovi: 0 obicno, 1 zaglavlje, 2 datum i vrijeme; paleta (3+3k stavka, 4+3k stavka-datum, 5+3k naslov grupe);
    # od 3+3*paleta: stilovi dodatnih listova i datum bez vremena ($XS, 1.13.0)
    $cellXfs = '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0"/>' +
        '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1"/>' +
        '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' + $xfs.ToString() + (Get-XlsxExtraXfs)
    if ($picPx -gt 0) {
        # sa slikama (3.37.0): tekst na sredini visine reda (pored slike), ne na dnu; postojeca poravnanja ostaju
        $cellXfs = [regex]::Replace($cellXfs, '<xf ([^>]*?)/>', '<xf $1 applyAlignment="1"><alignment vertical="center"/></xf>')
        $cellXfs = [regex]::Replace($cellXfs, '<alignment (?![^>]*vertical=)', '<alignment vertical="center" ')
    }
    $parts['xl/styles.xml'] = $head +
        '<styleSheet xmlns="' + $nsMain + '">' +
        '<numFmts count="2"><numFmt numFmtId="164" formatCode="dd.mm.yyyy hh:mm"/><numFmt numFmtId="165" formatCode="dd.mm.yyyy"/></numFmts>' +
        '<fonts count="5"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="11"/><color rgb="FF201F21"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="14"/><color rgb="FF201F21"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><sz val="9"/><color rgb="FF6B6B6B"/><name val="Calibri"/><family val="2"/></font>' +
        '<font><b/><sz val="16"/><color rgb="FF201F21"/><name val="Calibri"/><family val="2"/></font></fonts>' +
        '<fills count="' + (5 + 2 * $XlsxPalette.Count) + '"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF7931D"/><bgColor indexed="64"/></patternFill></fill>' + $fills.ToString() +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFF2F2F2"/><bgColor indexed="64"/></patternFill></fill>' +
        '<fill><patternFill patternType="solid"><fgColor rgb="FFFFF4E5"/><bgColor indexed="64"/></patternFill></fill></fills>' +
        '<borders count="3"><border><left/><right/><top/><bottom/><diagonal/></border>' +
        '<border><left/><right/><top style="thin"><color rgb="FFBFBFBF"/></top><bottom/><diagonal/></border>' +
        '<border><left style="thin"><color rgb="FFF2D1A8"/></left><right style="thin"><color rgb="FFF2D1A8"/></right><top style="thin"><color rgb="FFF2D1A8"/></top><bottom style="thin"><color rgb="FFF2D1A8"/></bottom><diagonal/></border></borders>' +
        '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"' + $(if ($picPx -gt 0) { ' applyAlignment="1"><alignment vertical="center"/></xf>' } else { '/>' }) + '</cellStyleXfs>' +
        '<cellXfs count="' + (3 + 3 * $XlsxPalette.Count + 15 + $XlsxPalette.Count) + '">' + $cellXfs + '</cellXfs>' +
        '<cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles>' +
        '</styleSheet>'

    if ($null -ne $FirmHead) { Set-XlsxLetterhead $parts $FirmHead }                     # 3.74.0 / 1.38.0: zaglavlje firme
    if ($null -ne $TblLook) { Set-XlsxTblLook $parts $TblLook $XlsxPalette.Count }          # 3.72.0 / 1.37.0: izgled tabele
    $fs = [System.IO.File]::Open($path, [System.IO.FileMode]::Create, [System.IO.FileAccess]::Write)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($p in $parts.GetEnumerator()) {
                $entry = $zip.CreateEntry($p.Key, [System.IO.Compression.CompressionLevel]::Optimal)
                $st = $entry.Open()
                try {
                    if ($p.Value -is [byte[]]) { $bytes = $p.Value } else { $bytes = $utf8.GetBytes([string]$p.Value) }      # slika: bajtovi kakvi jesu
                    $st.Write($bytes, 0, $bytes.Length)
                } finally { $st.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}

# ---------- dodatni listovi Excela (1.13.0): Sumarno (tabele po kriterijumima) i Analitika (pokazatelji i grafikoni) ----------
# Indeksi stilova (cellXfs) poslije 3 + 3 * paleta (27): brojevi, red UKUPNO, naslov, pokazatelji, procenat, datum bez vremena,
# tekst u vise redova (prelom)
# AkcR (3.42.0 / 1.22.0): cijena sa akcijom - tekst desno; AkcR + 1 + k = isto u boji palete k (grupe)
$XS = @{ Num = 27; Int = 28; TotTxt = 29; TotNum = 30; TotInt = 31; Title = 32; KpiLbl = 33; KpiVal = 34; KpiInt = 35; Pct = 36; TotPct = 37; Sub = 38; DateOnly = 39; Wrap = 40; AkcR = 41 }
function Get-XlsxExtraXfs {
    # fontovi: 1 podebljano, 2 naslov 14, 3 sivo 9, 4 podebljano 16; fill 19 sivi (UKUPNO), 20 svijetlo narandzasti (pokazatelj);
    # border 1 linija iznad (UKUPNO), 2 okvir (pokazatelj); numFmt 4 = #,##0.00, 3 = #,##0, 2 = 0.00, 165 = dd.mm.yyyy
    $f1 = 3 + 2 * $XlsxPalette.Count; $f2 = $f1 + 1
    return '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
           '<xf numFmtId="3" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
           '<xf numFmtId="0" fontId="1" fillId="' + $f1 + '" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1"/>' +
           '<xf numFmtId="4" fontId="1" fillId="' + $f1 + '" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>' +
           '<xf numFmtId="3" fontId="1" fillId="' + $f1 + '" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>' +
           '<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
           '<xf numFmtId="0" fontId="3" fillId="' + $f2 + '" borderId="2" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="bottom" wrapText="1"/></xf>' +
           '<xf numFmtId="4" fontId="4" fillId="' + $f2 + '" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
           '<xf numFmtId="3" fontId="4" fillId="' + $f2 + '" borderId="2" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="center"/></xf>' +
           '<xf numFmtId="2" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
           '<xf numFmtId="2" fontId="1" fillId="' + $f1 + '" borderId="1" xfId="0" applyNumberFormat="1" applyFont="1" applyFill="1" applyBorder="1"/>' +
           '<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>' +
           '<xf numFmtId="165" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1"/>' +
           '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
           '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="right"/></xf>' +
           (-join (0..($XlsxPalette.Count - 1) | ForEach-Object { '<xf numFmtId="0" fontId="0" fillId="' + (3 + 2 * $_) + '" borderId="0" xfId="0" applyFill="1" applyAlignment="1"><alignment horizontal="right"/></xf>' }))
}
function Test-XlsxNum($v) { return ($v -is [byte] -or $v -is [int16] -or $v -is [int] -or $v -is [long] -or $v -is [decimal] -or $v -is [double] -or $v -is [single] -or $v -is [CerAkcPrice]) }
# Celija dodatnog lista: prazno / datum / broj / tekst, sa stilom ($s = 0: bez stila)
function New-XlsxCell([string]$ref, $v, [int]$s) {
    $sa = $(if ($s) { ' s="' + $s + '"' } else { '' })
    if ($null -eq $v -or $v -is [DBNull] -or ($v -is [string] -and -not $v)) { if ($s) { return '<c r="' + $ref + '"' + $sa + '/>' } else { return '' } }
    if ($v -is [datetime]) { return '<c r="' + $ref + '"' + $sa + '><v>' + $v.ToOADate().ToString([Globalization.CultureInfo]::InvariantCulture) + '</v></c>' }
    if (Test-XlsxNum $v) { return '<c r="' + $ref + '"' + $sa + '><v>' + ([IConvertible]$v).ToString([Globalization.CultureInfo]::InvariantCulture) + '</v></c>' }
    return '<c r="' + $ref + '" t="inlineStr"' + $sa + '><is><t xml:space="preserve">' + (ConvertTo-XmlText ([string]$v)) + '</t></is></c>'
}
function Get-XlsxShownLen($v, [string]$kind) {
    if ($null -eq $v -or $v -is [DBNull]) { return 0 }
    if (Test-XlsxNum $v) { return ([decimal]$v).ToString($(if ($kind -eq 'int') { 'N0' } else { 'N2' }), [Globalization.CultureInfo]::GetCultureInfo('en-US')).Length }
    return ([string]$v).Length
}
# List Sumarno: blokovi @{ Title; Headers; Kinds (text / num / int / pct po koloni); Rows; Total (niz ili $null) }, jedan ispod drugog
function New-XlsxBlocksXml($blocks) {
    $sd = New-Object System.Text.StringBuilder
    $w = New-Object 'int[]' 30
    $r = 0; $maxC = 1
    foreach ($b in $blocks) {
        $n = [Math]::Min(30, @($b.Headers).Count); if ($n -gt $maxC) { $maxC = $n }
        $r++; [void]$sd.Append('<row r="' + $r + '" ht="22" customHeight="1">' + (New-XlsxCell "A$r" ([string]$b.Title) $XS.Title) + '</row>')
        $r++; [void]$sd.Append('<row r="' + $r + '">')
        for ($c = 0; $c -lt $n; $c++) {
            [void]$sd.Append((New-XlsxCell ((Get-XlsxColName $c) + $r) ([string]$b.Headers[$c]) 1))
            $w[$c] = [Math]::Max($w[$c], ([string]$b.Headers[$c]).Length + 2)
        }
        [void]$sd.Append('</row>')
        $lines = New-Object System.Collections.ArrayList
        foreach ($vals in $b.Rows) { [void]$lines.Add(@{ V = $vals; T = $false }) }
        if ($null -ne $b.Total) { [void]$lines.Add(@{ V = $b.Total; T = $true }) }
        foreach ($ln in $lines) {
            $r++; [void]$sd.Append('<row r="' + $r + '">')
            for ($c = 0; $c -lt $n; $c++) {
                $k = [string]$b.Kinds[$c]; $v = $ln.V[$c]
                $s = $(if ($ln.T) { switch ($k) { 'num' { $XS.TotNum } 'int' { $XS.TotInt } 'pct' { $XS.TotPct } default { $XS.TotTxt } } }
                       else { switch ($k) { 'num' { $XS.Num } 'int' { $XS.Int } 'pct' { $XS.Pct } default { 0 } } })
                [void]$sd.Append((New-XlsxCell ((Get-XlsxColName $c) + $r) $v $s))
                $w[$c] = [Math]::Min(60, [Math]::Max($w[$c], (Get-XlsxShownLen $v $k) + 2))
            }
            [void]$sd.Append('</row>')
        }
        $r++                                                              # prazan red izmedju tabela
    }
    $cols = New-Object System.Text.StringBuilder
    for ($c = 0; $c -lt $maxC; $c++) { [void]$cols.Append('<col min="' + ($c + 1) + '" max="' + ($c + 1) + '" width="' + [Math]::Max(10, $w[$c]) + '" customWidth="1"/>') }
    return '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
           '<dimension ref="A1:' + (Get-XlsxColName ($maxC - 1)) + [Math]::Max(1, $r) + '"/><sheetViews><sheetView workbookViewId="0"/></sheetViews>' +
           '<sheetFormatPr defaultRowHeight="15"/><cols>' + $cols.ToString() + '</cols><sheetData>' + $sd.ToString() + '</sheetData></worksheet>'
}
# Boje grafikona (bez teme Excela): narandzasta Cer IT, plava, zelena, ljubicasta, crvena, roza, siva, zuta, tirkizna, lila
$ChartColors = @('F7931D', '378ADD', '1D9E75', '7F77DD', 'D85A30', 'C2185B', '8C8C8C', 'E8B400', '2BB3C0', 'B57EDC')
function Get-XlsxChartTx([int]$sz, [bool]$bold) {
    return '<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="' + $sz + '"' + $(if ($bold) { ' b="1"' } else { ' b="0"' }) +
           '><a:solidFill><a:srgbClr val="404040"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="en-US"/></a:p></c:txPr>'
}
# Jedan grafikon (DrawingML): $ch = @{ Type = bar (vodoravne trake) / col (stubci) / line / pie / doughnut; Title; Name; Cats; Vals }
# $catRef / $valRef / $nameRef = opsezi celija na listu Analitika (Excel crta iz celija, bez kesa)
function New-XlsxChartXml($ch, [string]$catRef, [string]$valRef, [string]$nameRef) {
    $nsC = 'http://schemas.openxmlformats.org/drawingml/2006/chart'; $nsA = 'http://schemas.openxmlformats.org/drawingml/2006/main'
    $nsR = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $title = '<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200" b="1"/></a:pPr><a:r><a:rPr lang="en-US" sz="1200" b="1">' +
             '<a:solidFill><a:srgbClr val="303030"/></a:solidFill></a:rPr><a:t>' + (ConvertTo-XmlText ([string]$ch.Title)) + '</a:t></a:r></a:p></c:rich></c:tx>' +
             '<c:overlay val="0"/></c:title><c:autoTitleDeleted val="0"/>'
    $ser0 = '<c:idx val="0"/><c:order val="0"/><c:tx><c:strRef><c:f>' + (ConvertTo-XmlText $nameRef) + '</c:f></c:strRef></c:tx>'
    $cat = '<c:cat><c:strRef><c:f>' + (ConvertTo-XmlText $catRef) + '</c:f></c:strRef></c:cat>'
    $val = '<c:val><c:numRef><c:f>' + (ConvertTo-XmlText $valRef) + '</c:f></c:numRef></c:val>'
    $noFill = '<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr>'
    $legend = ''
    $type = [string]$ch.Type
    if ($type -eq 'pie' -or $type -eq 'doughnut') {
        $dpt = New-Object System.Text.StringBuilder
        for ($i = 0; $i -lt @($ch.Vals).Count; $i++) {
            [void]$dpt.Append('<c:dPt><c:idx val="' + $i + '"/><c:bubble3D val="0"/><c:spPr><a:solidFill><a:srgbClr val="' + $ChartColors[$i % $ChartColors.Count] +
                              '"/></a:solidFill><a:ln w="12700"><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill></a:ln></c:spPr></c:dPt>')
        }
        $lbl = '<c:dLbls><c:numFmt formatCode="0%" sourceLinked="0"/>' + $noFill + (Get-XlsxChartTx 900 $true) +
               '<c:showLegendKey val="0"/><c:showVal val="0"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="1"/><c:showBubbleSize val="0"/><c:showLeaderLines val="1"/></c:dLbls>'
        $ser = '<c:ser>' + $ser0 + $dpt.ToString() + $lbl + $cat + $val + '</c:ser>'
        $plot = $(if ($type -eq 'pie') { '<c:pieChart><c:varyColors val="1"/>' + $ser + '<c:firstSliceAng val="0"/></c:pieChart>' }
                  else { '<c:doughnutChart><c:varyColors val="1"/>' + $ser + '<c:firstSliceAng val="0"/><c:holeSize val="55"/></c:doughnutChart>' })
        $legend = '<c:legend><c:legendPos val="r"/><c:overlay val="0"/>' + (Get-XlsxChartTx 900 $false) + '</c:legend>'
    } else {
        $col = $ChartColors[0]
        $horiz = ($type -eq 'bar')
        $catPos = $(if ($horiz) { 'l' } else { 'b' }); $valPos = $(if ($horiz) { 'b' } else { 'l' })
        if ($type -eq 'line') {
            $ser = '<c:ser>' + $ser0 + '<c:spPr><a:ln w="28575" cap="rnd"><a:solidFill><a:srgbClr val="' + $col + '"/></a:solidFill><a:round/></a:ln></c:spPr>' +
                   '<c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="' + $col + '"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker>' +
                   $cat + $val + '<c:smooth val="0"/></c:ser>'
            $plot = '<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>' + $ser + '<c:marker val="1"/><c:axId val="5101"/><c:axId val="5102"/></c:lineChart>'
        } else {
            $lbl = '<c:dLbls><c:numFmt formatCode="#,##0" sourceLinked="0"/>' + $noFill + (Get-XlsxChartTx 800 $false) +
                   '<c:dLblPos val="outEnd"/><c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>'
            $ser = '<c:ser>' + $ser0 + '<c:spPr><a:solidFill><a:srgbClr val="' + $col + '"/></a:solidFill></c:spPr><c:invertIfNegative val="0"/>' + $lbl + $cat + $val + '</c:ser>'
            $plot = '<c:barChart><c:barDir val="' + $type + '"/><c:grouping val="clustered"/><c:varyColors val="0"/>' + $ser +
                    '<c:gapWidth val="60"/><c:axId val="5101"/><c:axId val="5102"/></c:barChart>'
        }
        # trake i stubici bez negativnih vrijednosti: osa vrijednosti od 0 (1.14.0)
        $valMin = $(if ($type -ne 'line' -and @($ch.Vals | Where-Object { [decimal]$_ -lt 0 }).Count -eq 0) { '<c:min val="0"/>' } else { '' })
        $plot += '<c:catAx><c:axId val="5101"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="' + $catPos + '"/>' +
                 '<c:numFmt formatCode="General" sourceLinked="1"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
                 '<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="BFBFBF"/></a:solidFill></a:ln></c:spPr>' + (Get-XlsxChartTx 900 $false) +
                 '<c:crossAx val="5102"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>' +
                 '<c:valAx><c:axId val="5102"/><c:scaling><c:orientation val="minMax"/>' + $valMin + '</c:scaling><c:delete val="0"/><c:axPos val="' + $valPos + '"/>' +
                 '<c:majorGridlines><c:spPr><a:ln w="6350"><a:solidFill><a:srgbClr val="E6E6E6"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>' +
                 '<c:numFmt formatCode="#,##0" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>' +
                 '<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>' + (Get-XlsxChartTx 900 $false) +
                 '<c:crossAx val="5101"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>'
    }
    return '<c:chartSpace xmlns:c="' + $nsC + '" xmlns:a="' + $nsA + '" xmlns:r="' + $nsR + '"><c:date1904 val="0"/><c:roundedCorners val="0"/>' +
           '<c:chart>' + $title + '<c:plotArea><c:layout/>' + $plot + '</c:plotArea>' + $legend + '<c:plotVisOnly val="1"/><c:dispBlanksAs val="gap"/></c:chart>' +
           '<c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="D9D9D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>'
}
# List Analitika: naslov, pokazatelji (po 7 u redu), grafikoni po 2 u redu, ispod njih podaci za grafikone (Excel crta iz tih celija)
# $a = @{ Title; Subtitle; Kpis = @(@{ Label; Value; Int }); Charts = @(@{ Type; Title; Name; Cats; Vals }) }
function New-XlsxAnalytics($a, [string]$sheet) {
    $sd = New-Object System.Text.StringBuilder
    $q = "'" + $sheet.Replace("'", "''") + "'!"
    [void]$sd.Append('<row r="1" ht="22" customHeight="1">' + (New-XlsxCell 'A1' ([string]$a.Title) $XS.Title) + '</row>')
    [void]$sd.Append('<row r="2">' + (New-XlsxCell 'A2' ([string]$a.Subtitle) $XS.Sub) + '</row>')
    $kpis = @($a.Kpis); $r = 3
    for ($i = 0; $i -lt $kpis.Count; $i += 7) {
        $r++; [void]$sd.Append('<row r="' + $r + '" ht="30" customHeight="1">')
        for ($j = $i; $j -lt [Math]::Min($i + 7, $kpis.Count); $j++) { [void]$sd.Append((New-XlsxCell ((Get-XlsxColName ($j - $i)) + $r) ([string]$kpis[$j].Label) $XS.KpiLbl)) }
        [void]$sd.Append('</row>')
        $r++; [void]$sd.Append('<row r="' + $r + '" ht="30" customHeight="1">')
        for ($j = $i; $j -lt [Math]::Min($i + 7, $kpis.Count); $j++) {
            [void]$sd.Append((New-XlsxCell ((Get-XlsxColName ($j - $i)) + $r) $kpis[$j].Value $(if ($kpis[$j].Int) { $XS.KpiInt } else { $XS.KpiVal })))
        }
        [void]$sd.Append('</row>')
    }
    $charts = @($a.Charts | Where-Object { $null -ne $_ -and @($_.Vals).Count -gt 0 })
    $top = $r + 1                                                         # 0-based red za prvi grafikon (jedan prazan red)
    $rowsCh = [int][Math]::Ceiling($charts.Count / 2.0)
    $r = $top + 20 * $rowsCh + 1
    $chartXml = New-Object System.Collections.ArrayList
    $dr = New-Object System.Text.StringBuilder
    if ($charts.Count -gt 0) {
        $r++; [void]$sd.Append('<row r="' + $r + '" ht="22" customHeight="1">' + (New-XlsxCell "A$r" 'Podaci za grafikone' $XS.Title) + '</row>')
    }
    for ($k = 0; $k -lt $charts.Count; $k++) {
        $ch = $charts[$k]
        $r += 2; [void]$sd.Append('<row r="' + $r + '">' + (New-XlsxCell "A$r" ([string]$ch.Title) $XS.TotTxt) + (New-XlsxCell "B$r" ([string]$ch.Name) $XS.TotTxt) + '</row>')
        $nameRef = $q + '$B$' + $r
        $r1 = $r + 1
        for ($i = 0; $i -lt @($ch.Vals).Count; $i++) {
            $r++; [void]$sd.Append('<row r="' + $r + '">' + (New-XlsxCell "A$r" ([string]$ch.Cats[$i]) 0) + (New-XlsxCell "B$r" $ch.Vals[$i] $XS.Num) + '</row>')
        }
        [void]$chartXml.Add((New-XlsxChartXml $ch ($q + '$A$' + $r1 + ':$A$' + $r) ($q + '$B$' + $r1 + ':$B$' + $r) $nameRef))
        $c0 = ($k % 2) * 7; $r0 = $top + 20 * [Math]::Floor($k / 2)
        [void]$dr.Append('<xdr:twoCellAnchor editAs="oneCell"><xdr:from><xdr:col>' + $c0 + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + $r0 + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>' +
                         '<xdr:to><xdr:col>' + ($c0 + 7) + '</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>' + ($r0 + 19) + '</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to>' +
                         '<xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="' + ($k + 2) + '" name="Grafikon ' + ($k + 1) + '"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr>' +
                         '<xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart">' +
                         '<c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId' + ($k + 1) + '"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>')
    }
    $cols = '<col min="1" max="1" width="34" customWidth="1"/><col min="2" max="14" width="17" customWidth="1"/>'
    $xml = '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
           '<dimension ref="A1:N' + [Math]::Max(1, $r) + '"/><sheetViews><sheetView showGridLines="0" workbookViewId="0"/></sheetViews>' +
           '<sheetFormatPr defaultRowHeight="15"/><cols>' + $cols + '</cols><sheetData>' + $sd.ToString() + '</sheetData>' +
           $(if ($charts.Count -gt 0) { '<drawing r:id="rId1"/>' } else { '' }) + '</worksheet>'
    $drawing = '<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" ' +
               'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' + $dr.ToString() + '</xdr:wsDr>'
    return @{ Xml = $xml; Drawing = $drawing; Charts = $chartXml }
}

# ---------- izgled, sumarna tabela i analitika za bilo koju tabelu (Posalji na e-mail iz tabele, Vlastiti upit) ----------
# Isti kod je u Cer IT-u (06-Excel-i-email.ps1, 3.30) i u Posalji-Izvjestaje.ps1 (1.17.0). $heads = nazivi kolona,
# $rows = lista nizova vrijednosti; $gi = kolona po kojoj se grupise; $vi = brojcana kolona vrijednosti (-1 = broj redova).
function Test-GenNum($v) { return ($v -is [byte] -or $v -is [int16] -or $v -is [int] -or $v -is [long] -or $v -is [decimal] -or $v -is [double] -or $v -is [single] -or $v -is [CerAkcPrice]) }
function Get-GenKey($v) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return '(prazno)' }
    if ($v -is [datetime]) { return $v.ToString('dd.MM.yyyy') }
    $s = ([string]$v).Trim()
    if (-not $s) { return '(prazno)' }
    return $s
}
function Format-GenLabel([string]$s, [int]$max = 40) { $s = $s.Trim(); if ($s.Length -gt $max) { return $s.Substring(0, $max - 1) + '…' }; return $s }
# Vrsta kolone: num (sve popunjene vrijednosti su brojevi), date (sve su datumi) ili text
function Get-GenColKinds([string[]]$heads, $rows) {
    $kinds = New-Object 'string[]' $heads.Count
    for ($c = 0; $c -lt $heads.Count; $c++) {
        $num = 0; $dat = 0; $txt = 0
        foreach ($vals in $rows) {
            $v = $vals[$c]
            if ($null -eq $v -or $v -is [System.DBNull] -or ($v -is [string] -and -not $v.Trim())) { continue }
            if (Test-GenNum $v) { $num++ } elseif ($v -is [datetime]) { $dat++ } else { $txt++ }
        }
        $kinds[$c] = $(if ($num -gt 0 -and $dat + $txt -eq 0) { 'num' } elseif ($dat -gt 0 -and $num + $txt -eq 0) { 'date' } else { 'text' })
    }
    return , $kinds
}
function Format-GenRows([int]$n) {
    if ($n % 10 -eq 1 -and $n % 100 -ne 11) { return "$n red" }
    if (($n % 10) -in 2..4 -and ($n % 100) -notin 12..14) { return "$n reda" }
    return "$n redova"
}
# Zbir po koloni $gi: kljuc -> @{ N = broj redova; S = zbirovi brojcanih kolona; V = vrijednost (kolona $vi ili broj redova) }
function Get-GenAgg($rows, [int]$gi, [int]$vi, $numIdx) {
    $agg = @{}
    foreach ($vals in $rows) {
        $k = Get-GenKey $vals[$gi]
        if (-not $agg.ContainsKey($k)) { $agg[$k] = @{ N = 0; S = @{}; V = [decimal]0 } }
        $a = $agg[$k]; $a.N++
        foreach ($c in $numIdx) { $v = $vals[$c]; if (Test-GenNum $v) { if (-not $a.S.ContainsKey($c)) { $a.S[$c] = [decimal]0 }; $a.S[$c] += [decimal]$v } }
        if ($vi -ge 0) { $v = $vals[$vi]; if (Test-GenNum $v) { $a.V += [decimal]$v } } else { $a.V += 1 }
    }
    return $agg
}
# Izgled tabele: grupe po koloni $gi (po nazivu; prazno na kraju), svaka svojom bojom
function Get-GenGroups([string[]]$heads, $rows, [int]$gi) {
    $groups = @{}
    foreach ($vals in $rows) {
        $k = Get-GenKey $vals[$gi]
        if (-not $groups.ContainsKey($k)) { $groups[$k] = New-Object System.Collections.ArrayList }
        [void]$groups[$k].Add($vals)
    }
    $list = New-Object System.Collections.ArrayList
    foreach ($k in @($groups.Keys | Sort-Object @{ Expression = { $_.StartsWith('(') } }, @{ Expression = { $_ } })) {      # (prazno), (bez ...) na kraju
        [void]$list.Add(@{ Key = $k; Title = "$($heads[$gi]): $k  ·  $(Format-GenRows $groups[$k].Count)"; Rows = $groups[$k] })
    }
    return , $list
}
# Sumarna tabela po koloni $gi: Redova, zbir brojcanih kolona (najvise 6), vrijednost (predzadnja) i Udio %
function Get-GenSummaryBlocks([string[]]$heads, $rows, [string[]]$kinds, [int]$gi, [int]$vi) {
    $numIdx = @(for ($c = 0; $c -lt $heads.Count; $c++) { if ($kinds[$c] -eq 'num' -and $c -ne $gi -and $c -ne $vi) { $c } }) | Select-Object -First 6
    $numIdx = @($numIdx)
    $agg = Get-GenAgg $rows $gi $vi $numIdx
    $tot = [decimal]0; $tN = 0; $tS = @{}
    foreach ($k in $agg.Keys) { $tot += $agg[$k].V; $tN += $agg[$k].N; foreach ($c in $numIdx) { if ($agg[$k].S.ContainsKey($c)) { $tS[$c] = [decimal]$tS[$c] + $agg[$k].S[$c] } } }
    $hdr = New-Object System.Collections.ArrayList; $knd = New-Object System.Collections.ArrayList
    [void]$hdr.Add($heads[$gi]); [void]$knd.Add('text')
    if ($vi -ge 0) { [void]$hdr.Add('Redova'); [void]$knd.Add('int') }
    foreach ($c in $numIdx) { [void]$hdr.Add($heads[$c]); [void]$knd.Add('num') }
    if ($vi -ge 0) { [void]$hdr.Add($heads[$vi]); [void]$knd.Add('num') } else { [void]$hdr.Add('Redova'); [void]$knd.Add('int') }
    [void]$hdr.Add('Udio %'); [void]$knd.Add('pct')
    $out = New-Object System.Collections.ArrayList
    foreach ($k in @($agg.Keys | Sort-Object { $agg[$_].V } -Descending)) {
        $a = $agg[$k]
        $row = New-Object System.Collections.ArrayList
        [void]$row.Add($k)
        if ($vi -ge 0) { [void]$row.Add([int]$a.N) }
        foreach ($c in $numIdx) { [void]$row.Add([decimal]$a.S[$c]) }
        if ($vi -ge 0) { [void]$row.Add([decimal]$a.V) } else { [void]$row.Add([int]$a.N) }
        [void]$row.Add($(if ($tot -ne 0) { [decimal][Math]::Round($a.V / $tot * 100, 2) } else { [decimal]0 }))
        [void]$out.Add($row.ToArray())
    }
    $trow = New-Object System.Collections.ArrayList
    [void]$trow.Add('UKUPNO')
    if ($vi -ge 0) { [void]$trow.Add([int]$tN) }
    foreach ($c in $numIdx) { [void]$trow.Add([decimal]$tS[$c]) }
    if ($vi -ge 0) { [void]$trow.Add($tot) } else { [void]$trow.Add([int]$tN) }
    [void]$trow.Add([decimal]100)
    $blocks = New-Object System.Collections.ArrayList
    [void]$blocks.Add(@{ Title = "Po koloni: $($heads[$gi])"; Headers = $hdr.ToArray(); Kinds = $knd.ToArray(); Rows = $out; Total = $trow.ToArray() })
    return , $blocks
}
# Prvih $n po vrijednosti + Ostalo (samo pozitivne); ulaz: lista @{ L; V }
function Get-GenTopShare($list, [int]$n = 7) {
    $pos = @($list | Where-Object { [decimal]$_.V -gt 0 } | Sort-Object { [decimal]$_.V } -Descending)
    $cats = New-Object System.Collections.ArrayList; $vals = New-Object System.Collections.ArrayList
    $rest = [decimal]0
    for ($i = 0; $i -lt $pos.Count; $i++) {
        if ($i -lt $n) { [void]$cats.Add((Format-GenLabel ([string]$pos[$i].L) 34)); [void]$vals.Add([decimal]$pos[$i].V) } else { $rest += [decimal]$pos[$i].V }
    }
    if ($rest -gt 0) { [void]$cats.Add('Ostalo'); [void]$vals.Add($rest) }
    return @{ Cats = $cats.ToArray(); Vals = $vals.ToArray() }
}
# Analitika: pokazatelji (redova, razlicitih, zbirovi brojcanih kolona) i grafikoni (top 10, udio, broj redova po grupi,
# po datumu iz prve kolone datuma, udio po koloni sa 2 - 12 razlicitih vrijednosti)
function New-GenAnalytics([string]$title, [string]$sub, [string[]]$heads, $rows, [string[]]$kinds, [int]$gi, [int]$vi) {
    $n = @($rows).Count
    $vname = $(if ($vi -ge 0) { $heads[$vi] } else { 'Broj redova' })
    $gname = $heads[$gi]
    $agg = Get-GenAgg $rows $gi $vi @()
    $kpis = New-Object System.Collections.ArrayList
    [void]$kpis.Add(@{ Label = 'Redova'; Value = $n; Int = $true })
    [void]$kpis.Add(@{ Label = "Različitih: $gname"; Value = $agg.Count; Int = $true })
    $shown = 0
    $sums = @{}
    for ($c = 0; $c -lt $heads.Count; $c++) {
        if ($kinds[$c] -ne 'num') { continue }
        $s = [decimal]0; foreach ($vals in $rows) { if (Test-GenNum $vals[$c]) { $s += [decimal]$vals[$c] } }
        $sums[$c] = $s
        if ($shown -lt 5 -or $c -eq $vi) { [void]$kpis.Add(@{ Label = "Zbir: $($heads[$c])"; Value = $s }); $shown++ }
    }
    if ($vi -ge 0 -and $n -gt 0) { [void]$kpis.Add(@{ Label = "Prosjek po redu: $vname"; Value = [decimal][Math]::Round([decimal]$sums[$vi] / $n, 2) }) }
    $charts = New-Object System.Collections.ArrayList
    $list = @($agg.Keys | ForEach-Object { @{ L = $_; V = $agg[$_].V } })
    $top = @($list | Where-Object { [decimal]$_.V -gt 0 } | Sort-Object { [decimal]$_.V } -Descending | Select-Object -First 10)
    if ($top.Count -gt 0) {
        [array]::Reverse($top)
        [void]$charts.Add(@{ Type = 'bar'; Title = "Top $($top.Count) - $gname ($vname)"; Name = $vname
                             Cats = @($top | ForEach-Object { Format-GenLabel ([string]$_.L) }); Vals = @($top | ForEach-Object { [decimal]$_.V }) })
    }
    $ts = Get-GenTopShare $list 7
    if ($ts.Vals.Count -gt 1) { [void]$charts.Add(@{ Type = 'pie'; Title = "Udio po koloni $gname ($vname)"; Name = $vname; Cats = $ts.Cats; Vals = $ts.Vals }) }
    if ($vi -ge 0) {
        $cnt = @($agg.Keys | Sort-Object { $agg[$_].N } -Descending | Select-Object -First 10)
        if ($cnt.Count -gt 0) {
            [void]$charts.Add(@{ Type = 'col'; Title = "Broj redova po koloni $gname"; Name = 'Redova'
                                 Cats = @($cnt | ForEach-Object { Format-GenLabel ([string]$_) 24 }); Vals = @($cnt | ForEach-Object { [decimal]$agg[$_].N }) })
        }
    }
    # po datumu (prva kolona datuma): po danima, preko 62 dana po mjesecima
    $di = -1; for ($c = 0; $c -lt $heads.Count; $c++) { if ($kinds[$c] -eq 'date') { $di = $c; break } }
    if ($di -ge 0) {
        $byDay = @{}
        foreach ($vals in $rows) {
            $d = $vals[$di]; if ($d -isnot [datetime]) { continue }
            $k = $d.Date
            if (-not $byDay.ContainsKey($k)) { $byDay[$k] = [decimal]0 }
            if ($vi -ge 0) { if (Test-GenNum $vals[$vi]) { $byDay[$k] += [decimal]$vals[$vi] } } else { $byDay[$k] += 1 }
        }
        $days = @($byDay.Keys | Sort-Object)
        if ($days.Count -gt 62) {
            $mo = [ordered]@{}
            foreach ($d in $days) { $k = $d.ToString('MM.yyyy'); if (-not $mo.Contains($k)) { $mo[$k] = [decimal]0 }; $mo[$k] += $byDay[$d] }
            [void]$charts.Add(@{ Type = 'col'; Title = "$vname po mjesecima ($($heads[$di]))"; Name = $vname; Cats = @($mo.Keys); Vals = @($mo.Values) })
        } elseif ($days.Count -gt 1) {
            [void]$charts.Add(@{ Type = 'line'; Title = "$vname po danima ($($heads[$di]))"; Name = $vname
                                 Cats = @($days | ForEach-Object { $_.ToString('dd.MM.') }); Vals = @($days | ForEach-Object { $byDay[$_] }) })
        }
    }
    # udio po prvoj drugoj tekstualnoj koloni sa 2 - 12 razlicitih vrijednosti (npr. DA / NE, status)
    for ($c = 0; $c -lt $heads.Count; $c++) {
        if ($c -eq $gi -or $kinds[$c] -ne 'text') { continue }
        $a2 = Get-GenAgg $rows $c $vi @()
        if ($a2.Count -lt 2 -or $a2.Count -gt 12) { continue }
        $ts2 = Get-GenTopShare @($a2.Keys | ForEach-Object { @{ L = $_; V = $a2[$_].V } }) 7
        if ($ts2.Vals.Count -gt 1) { [void]$charts.Add(@{ Type = 'doughnut'; Title = "Po koloni $($heads[$c]) ($vname)"; Name = $vname; Cats = $ts2.Cats; Vals = $ts2.Vals }) }
        break
    }
    return @{ Title = $title; Subtitle = $sub; Kpis = $kpis.ToArray(); Charts = $charts.ToArray() }
}
# Red UKUPNO: zbir brojcanih kolona, u prvoj koloni UKUPNO
function New-GenTotalRow([string[]]$heads, $rows, [string[]]$kinds) {
    $t = New-Object 'object[]' $heads.Count
    for ($c = 0; $c -lt $heads.Count; $c++) {
        if ($kinds[$c] -eq 'num' -and $c -gt 0) { $s = [decimal]0; foreach ($vals in $rows) { if (Test-GenNum $vals[$c]) { $s += [decimal]$vals[$c] } }; $t[$c] = $s }
        else { $t[$c] = '' }
    }
    $t[0] = 'UKUPNO'
    return , $t
}
# Prilog po izboru ($o: Layout = 'GRUPE', 'KARTICE' ili '', Gi, Vi, Analitika, Sumarno, Ukupno, Kinds - opciono): @{ Layout; Extra; Rows } za Write-Xlsx
function Get-GenXlsxParts([string]$title, [string]$sub, [string[]]$heads, $rows, $o) {
    $kinds = $o.Kinds                                                    # vrste kolona iz tipova (brze, 3.30.0 / 1.17.0)
    if ($null -eq $kinds -or @($kinds).Count -ne $heads.Count) { $kinds = Get-GenColKinds $heads $rows }
    $kinds = [string[]]$kinds
    $gi = [int]$o.Gi; $vi = [int]$o.Vi
    if ($gi -lt 0 -or $gi -ge $heads.Count) { $gi = 0 }
    if ($vi -ge $heads.Count -or ($vi -ge 0 -and $kinds[$vi] -ne 'num')) { $vi = -1 }
    $res = @{ Layout = $null; Extra = @{ Summary = $null; Analytics = $null }; Rows = $rows }
    if ($o.Layout -eq 'GRUPE') { $res.Layout = @{ Groups = (Get-GenGroups $heads $rows $gi); Gap = 1; TitleRow = $true } }
    elseif ($o.Layout -eq 'KARTICE') { $res.Layout = @{ Groups = (Get-GenGroups $heads $rows $gi); Gap = 1; TitleRow = $true; Sheets = $true } }      # svaka grupa na svom listu
    if ($o.Sumarno) { $res.Extra.Summary = Get-GenSummaryBlocks $heads $rows $kinds $gi $vi }
    if ($o.Analitika) { $res.Extra.Analytics = New-GenAnalytics "Analitika - $title" $sub $heads $rows $kinds $gi $vi }
    if ($o.Ukupno -and $null -eq $res.Layout) {
        $all = New-Object System.Collections.ArrayList
        foreach ($vals in $rows) { [void]$all.Add($vals) }
        [void]$all.Add((New-GenTotalRow $heads $rows $kinds))
        $res.Rows = $all
    }
    return $res
}

# Vlastiti upit: dozvoljen je samo JEDAN upit za citanje (SELECT ili WITH ... SELECT). Komentari, tekst pod navodnicima i
# [imena] se ne gledaju; zabranjene su naredbe koje mijenjaju podatke, bazu ili server. Vraca prazno (u redu) ili opis greske.
function Test-ReadOnlySql([string]$sql) {
    if (-not $sql -or -not $sql.Trim()) { return 'Upit je prazan.' }
    $s = [regex]::Replace($sql, '(?s)/\*.*?\*/', ' ')
    $s = [regex]::Replace($s, '--[^\r\n]*', ' ')
    $s = [regex]::Replace($s, "N?'(?:[^']|'')*'", ' 0 ')
    $s = [regex]::Replace($s, '\[[^\]]*\]', ' x ')
    $s = [regex]::Replace($s, '"[^"]*"', ' x ')
    if ($s -match "/\*|'|\[|""") { return 'Upit ima nezatvoren komentar, navodnik ili zagradu [ ].' }
    $s = $s.Trim().TrimEnd(';').Trim()
    if ($s.Contains(';')) { return 'Dozvoljen je samo jedan upit (bez ; između naredbi).' }
    if ($s -notmatch '^(?i)(SELECT|WITH)\b') { return 'Upit mora počinjati sa SELECT ili WITH (dozvoljeno je samo čitanje podataka).' }
    $rx = '(?i)\b(INSERT|UPDATE|DELETE|MERGE|DROP|ALTER|CREATE|TRUNCATE|EXEC|EXECUTE|GRANT|REVOKE|DENY|BACKUP|RESTORE|SHUTDOWN|KILL|DBCC|' +
          'OPENROWSET|OPENDATASOURCE|OPENQUERY|OPENXML|BULK|RECONFIGURE|USE|WAITFOR|INTO|DECLARE|SET|BEGIN|COMMIT|ROLLBACK|SAVE|GOTO|' +
          'RETURN|DISABLE|ENABLE|CURSOR|FETCH|DEALLOCATE|PRINT|RAISERROR|THROW|GO)\b|\b(xp|sp)_\w+'
    $bad = @([regex]::Matches($s, $rx) | ForEach-Object { $_.Value.ToUpper() } | Select-Object -Unique)
    if ($bad.Count -gt 0) { return "Nije dozvoljeno u vlastitom upitu: $($bad -join ', ') (dozvoljeno je samo čitanje: SELECT / WITH)." }
    return ''
}

# Kolone bez bindinga (npr. Serverska odjava) koje ipak idu u izvoz: @{ Col = kolona; Path = kolona u tabeli }
$ExportExtra = New-Object System.Collections.ArrayList
# Kolone sa slikom artikla (3.37.0, sablon PicCell; vrijednost = velicina slike u bajtovima): u izvoz idu kao slike izabrane velicine
$ExportPicCols = New-Object System.Collections.ArrayList
$APicMark = [string][char]1 + 'IMG:'                                    # oznaka slike u celiji podataka za izvoz (prati kljuc slike)
# Cijena sa akcijskim popustom (3.42.0, sabloni PriceAkcCell / PriceAkcBezCell): @{ Col = kolona; Old = kolona redovne cijene };
# red je na akciji kad je AkcBoja = 'on'. Excel: u celiji CerAkcPrice; PDF: tekst $AkcMark + stara + [char]2 + nova.
$ExportAkc = New-Object System.Collections.ArrayList
$AkcMark = [string][char]2 + 'AKC:'

# Izvoz tabele u .xlsx: kolone i redovi kako su prikazani (filteri, sortiranje, redoslijed kolona).
# Kolona sa kvacicama se preskace. $conn = konekcija iz koje je tabela ucitana (za naziv baze u imenu fajla).
# ---------- "Posalji na e-mail": tabela kao Excel prilog (salje server, Posalji-Izvjestaje.ps1) ----------
$mailXaml = Get-CerText 'xaml\mail.xaml'

# Kolone i redovi tabele kako su prikazani (iste kolone i redoslijed kao Izvoz u Excel). $null = prazna tabela.
# Brzo (3.30.0): DataView.ToTable kopira samo potrebne kolone, sa filterom i redoslijedom kako je prikazano (oko 10x brze
# od citanja celiju po celiju). Vrsta kolone (broj / datum / tekst) je iz tipa kolone - bez prolaza kroz podatke.
# Ident i Brend tabele (i kad su kolone sakrivene) idu uz podatke: za izgled priloga "po brendu" i "po objektima".
function Get-GridExport($grid) {
    $view = $grid.ItemsSource
    if ($null -eq $view -or $view -isnot [System.Data.DataView] -or $view.Count -eq 0) { return $null }
    $cols = New-Object System.Collections.ArrayList
    foreach ($c in @($grid.Columns | Sort-Object DisplayIndex)) {
        if ($c.Visibility -ne [System.Windows.Visibility]::Visible) { continue }
        $p = $null
        $isPic = $false
        foreach ($x in $ExportPicCols) { if ([object]::ReferenceEquals($x, $c)) { $isPic = $true; $p = $c.SortMemberPath } }
        foreach ($x in $ExportExtra) { if ([object]::ReferenceEquals($x.Col, $c)) { $p = $x.Path } }
        if (-not $p -and $c -is [System.Windows.Controls.DataGridBoundColumn]) {
            $b = $c.Binding
            if ($b -and $b.Path) { $p = $b.Path.Path }
        }
        if (-not $p -or -not $view.Table.Columns.Contains($p)) { continue }
        $old = $null
        foreach ($x in $ExportAkc) { if ([object]::ReferenceEquals($x.Col, $c) -and $view.Table.Columns.Contains([string]$x.Old)) { $old = [string]$x.Old } }
        [void]$cols.Add([pscustomobject]@{ Head = [string]$c.Header; Path = $p; Pic = $isPic; AkcOld = $old })
    }
    if ($cols.Count -eq 0) { return $null }
    $tc = $view.Table.Columns
    # cijena sa akcijom (3.42.0): redovna cijena i oznaka akcije idu uz podatke (nisu kolone u Excelu)
    $akc = New-Object System.Collections.ArrayList
    if ($tc.Contains('AkcBoja')) { for ($i = 0; $i -lt $cols.Count; $i++) { if ($cols[$i].AkcOld) { [void]$akc.Add(@{ I = $i; Old = $cols[$i].AkcOld; OI = -1 }) } } }
    $identPath = $null
    foreach ($p in @('Ident', 'acIdent')) { if ($tc.Contains($p)) { $identPath = $p; break } }
    $brandPath = $null
    if ($tc.Contains('Brend')) { $brandPath = 'Brend' }
    $klasPath = $null                                                    # 3.35.2: za grupe po primarnoj klasifikaciji
    foreach ($p in @('Klasifikacija', 'acClassif')) { if ($tc.Contains($p)) { $klasPath = $p; break } }
    $paths = New-Object System.Collections.ArrayList
    foreach ($c in $cols) { if (-not ($paths -contains $c.Path)) { [void]$paths.Add($c.Path) } }
    foreach ($p in @($identPath, $brandPath, $klasPath)) { if ($p -and -not ($paths -contains $p)) { [void]$paths.Add($p) } }
    if ($akc.Count -gt 0) { foreach ($p in @(@($akc | ForEach-Object { $_.Old }) + 'AkcBoja')) { if (-not ($paths -contains $p)) { [void]$paths.Add($p) } } }
    $t = $view.ToTable($false, [string[]]$paths.ToArray())
    $n = $cols.Count
    $ord = New-Object 'int[]' $n
    for ($i = 0; $i -lt $n; $i++) { $ord[$i] = $t.Columns.IndexOf($cols[$i].Path) }
    $fi = -1
    if ($akc.Count -gt 0) { $fi = $t.Columns.IndexOf('AkcBoja'); foreach ($a in $akc) { $a.OI = $t.Columns.IndexOf($a.Old) } }
    $direct = ($n -eq $t.Columns.Count -and $fi -lt 0)   # bez ponovljenih i dodatnih kolona: red tabele je vec u redoslijedu kolona
    $rows = New-Object System.Collections.ArrayList($t.Rows.Count)
    foreach ($r in $t.Rows) {
        $ia = $r.ItemArray
        if ($direct) { [void]$rows.Add($ia); continue }
        $vals = New-Object object[] $n
        for ($i = 0; $i -lt $n; $i++) { $vals[$i] = $ia[$ord[$i]] }
        if ($fi -ge 0 -and [string]$ia[$fi] -eq 'on') {
            # na akciji: nova cijena (broj za zbirove) + redovna za prikaz precrtano
            foreach ($a in $akc) {
                $nv = $vals[$a.I]; $ov = $ia[$a.OI]
                if ($null -ne $nv -and $nv -isnot [System.DBNull] -and $null -ne $ov -and $ov -isnot [System.DBNull] -and [decimal]$ov -ne [decimal]$nv) {
                    $vals[$a.I] = New-Object CerAkcPrice([decimal]$nv, [decimal]$ov)
                }
            }
        }
        [void]$rows.Add($vals)
    }
    $kinds = New-Object 'string[]' $n
    for ($i = 0; $i -lt $n; $i++) { $kinds[$i] = Get-GridColKind $t.Columns[$ord[$i]].DataType }
    $idents = $null; $brands = $null; $klas = $null
    if ($identPath) { $idents = Get-GridColText $t $t.Columns.IndexOf($identPath) }
    if ($brandPath) { $brands = Get-GridColText $t $t.Columns.IndexOf($brandPath) }
    if ($klasPath) { $klas = Get-GridColText $t $t.Columns.IndexOf($klasPath) }
    # slika artikla (3.37.0): u celiji oznaka [char]1 + 'IMG:' + kljuc slike (IDENT|bajtova) - Write-Xlsx stavi sliku, Kinds = img
    $pics = $null
    $pcs = [int[]]@(for ($i = 0; $i -lt $n; $i++) { if ($cols[$i].Pic) { $i } })
    if ($pcs.Count -gt 0) {
        $set = New-Object 'System.Collections.Generic.HashSet[string]'
        for ($ri = 0; $ri -lt $rows.Count; $ri++) {
            $vals = $rows[$ri]
            foreach ($pc in $pcs) {
                $len = $vals[$pc]; $key = $null
                if ($null -ne $idents -and $null -ne $len -and $len -isnot [System.DBNull] -and [long]$len -gt 0) { $key = $idents[$ri].ToUpperInvariant() + '|' + [long]$len }
                if ($key) { [void]$set.Add($key); $vals[$pc] = $APicMark + $key } else { $vals[$pc] = '' }
            }
        }
        foreach ($pc in $pcs) { $kinds[$pc] = 'img' }
        $pics = @{ Cols = $pcs; List = [string[]]@($set) }
    }
    return @{ Heads = [string[]]@($cols | ForEach-Object { $_.Head }); Rows = $rows; NCols = $n; Kinds = $kinds; Idents = $idents; Brands = $brands; Klas = $klas; Pics = $pics }
}
# Bez slika (izbor "Bez slika"): kopija podataka bez kolone Slika; indeksi izabrane kolone / vrijednosti u $o se pomjere
function Remove-GridPicCols($data, $o) {
    $pc = @($data.Pics.Cols)
    $keep = @(for ($i = 0; $i -lt $data.NCols; $i++) { if ($pc -notcontains $i) { $i } })
    $map = @{}; for ($j = 0; $j -lt $keep.Count; $j++) { $map[[int]$keep[$j]] = $j }
    $rows = New-Object System.Collections.ArrayList($data.Rows.Count)
    foreach ($vals in $data.Rows) { $nv = New-Object object[] $keep.Count; for ($j = 0; $j -lt $keep.Count; $j++) { $nv[$j] = $vals[$keep[$j]] }; [void]$rows.Add($nv) }
    $d2 = @{}; foreach ($k in @($data.Keys)) { $d2[$k] = $data[$k] }
    $d2.Heads = [string[]]@($keep | ForEach-Object { $data.Heads[$_] }); $d2.Rows = $rows; $d2.NCols = $keep.Count
    $d2.Kinds = [string[]]@($keep | ForEach-Object { $data.Kinds[$_] }); $d2.Pics = $null
    $o2 = $null
    if ($null -ne $o) {
        $o2 = @{}; foreach ($k in @($o.Keys)) { $o2[$k] = $o[$k] }
        foreach ($gk in @('G', 'V')) {
            if ($null -eq $o[$gk] -or [int]$o[$gk].Idx -lt 0) { continue }
            $x = @{}; foreach ($k in @($o[$gk].Keys)) { $x[$k] = $o[$gk][$k] }
            $x.Idx = $(if ($map.ContainsKey([int]$x.Idx)) { $map[[int]$x.Idx] } else { -1 })
            $o2[$gk] = $x
        }
    }
    return @{ Data = $d2; O = $o2 }
}
# Vrsta kolone po tipu podatka: num / date / text (isto kao Get-GenColKinds, bez citanja vrijednosti)
function Get-GridColKind([type]$t) {
    if ($t -eq [datetime]) { return 'date' }
    if (@([byte], [int16], [int], [long], [decimal], [double], [single]) -contains $t) { return 'num' }
    return 'text'
}
# Tekst jedne kolone za sve redove (prazno za NULL)
function Get-GridColText($t, [int]$ci) {
    $a = New-Object 'string[]' $t.Rows.Count
    $k = 0
    foreach ($r in $t.Rows) { $a[$k] = ([string]$r[$ci]).Trim(); $k++ }
    return , $a
}

# ---------- Mali pregled Excel tabele (3.32.0): pravila izvjestaja, Posalji na e-mail, Izvoz u Excel ----------
# Bijela "tabela" kao u Excelu: zaglavlje, redovi, grupe u bojama (palete iz Write-Xlsx), zbirovi i jezicci listova ispod.
# $spec: Heads, W (tezine kolona, opciono), Mode = PLAIN / GRUPE / KARTICE / BANDS (grupe kao Pantheonov ispis: naslov, stavke,
# zbir, prazan red - bez boja), Rows (PLAIN), Groups = @(@{ Name; Title; Rows; Sub }), Total, Sheet, SumTab (KARTICE: list
# sa zbirom po grupama), Extra (dodatni listovi: Sumarno, Analitika), TitleRow, Gap, More (grupa ima jos), Note (tekst ispod).
# $Look (3.72.0): izgled tabele; 'AUTO' = izbor iz Podesavanja ($TblLook), $null = kao ranije
# 3.74.0: zaglavlje firme u pregledu (logo i tekst za ispis iz Pantheona ako su ucitani, inace oznake mjesta)
function New-CerFirmPreview([double]$scale = 1.0) {
    $d = $state.PrnCompDb
    $g = New-Object System.Windows.Controls.Grid
    $g.Margin = [System.Windows.Thickness]::new(0, 0, 0, 6 * $scale)
    foreach ($x in @('Auto', '*')) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = $(if ($x -eq '*') { [System.Windows.GridLength]::new(1, [System.Windows.GridUnitType]::Star) } else { [System.Windows.GridLength]::Auto }); [void]$g.ColumnDefinitions.Add($cd) }
    $img = $null
    if ($null -ne $d -and $d.Logo -is [byte[]]) {
        try {
            $bi = New-Object System.Windows.Media.Imaging.BitmapImage
            $bi.BeginInit(); $bi.CacheOption = 'OnLoad'; $bi.StreamSource = New-Object System.IO.MemoryStream(, [byte[]]$d.Logo); $bi.EndInit(); $bi.Freeze()
            $img = New-Object System.Windows.Controls.Image; $img.Source = $bi; $img.MaxHeight = 30 * $scale; $img.MaxWidth = 96 * $scale; $img.Stretch = 'Uniform'; $img.VerticalAlignment = 'Center'
        } catch { $img = $null }
    }
    if ($null -eq $img) {
        $img = New-Object System.Windows.Controls.Border
        $img.Width = 54 * $scale; $img.Height = 24 * $scale; $img.CornerRadius = [System.Windows.CornerRadius]::new(3); $img.Background = New-CerBrush '#EEF1F4'; $img.VerticalAlignment = 'Center'
        $lt = New-Object System.Windows.Controls.TextBlock; $lt.Text = 'LOGO'; $lt.FontSize = 7.5 * $scale; $lt.FontWeight = 'SemiBold'; $lt.Foreground = New-CerBrush '#8A96A3'; $lt.HorizontalAlignment = 'Center'; $lt.VerticalAlignment = 'Center'
        $img.Child = $lt
    }
    [void]$g.Children.Add($img)
    $tx = New-Object System.Windows.Controls.StackPanel; $tx.HorizontalAlignment = 'Right'; $tx.Margin = [System.Windows.Thickness]::new(10, 0, 0, 0); $tx.VerticalAlignment = 'Center'
    $la = @(); $lb = @()
    if ($null -ne $d) { $la = @(([string]$d.A) -split "`n" | Where-Object { $_.Trim() } | Select-Object -First 2); $lb = @(([string]$d.B) -split "`n" | Where-Object { $_.Trim() } | Select-Object -First 3) }
    if ($la.Count -eq 0 -and $lb.Count -eq 0) { $la = @('Naziv firme'); $lb = @('Adresa, PIB, PDV broj', 'Telefon, e-mail, žiro račun') }
    foreach ($l in $la) { $t = New-Object System.Windows.Controls.TextBlock; $t.Text = $l.Trim(); $t.FontSize = 9 * $scale; $t.FontWeight = 'SemiBold'; $t.Foreground = New-CerBrush '#1F2328'; $t.TextAlignment = 'Right'; $t.TextTrimming = 'CharacterEllipsis'; [void]$tx.Children.Add($t) }
    foreach ($l in $lb) { $t = New-Object System.Windows.Controls.TextBlock; $t.Text = $l.Trim(); $t.FontSize = 7 * $scale; $t.Foreground = New-CerBrush '#5F6B76'; $t.TextAlignment = 'Right'; $t.TextTrimming = 'CharacterEllipsis'; [void]$tx.Children.Add($t) }
    [System.Windows.Controls.Grid]::SetColumn($tx, 1); [void]$g.Children.Add($tx)
    $wrap = New-Object System.Windows.Controls.Border
    $wrap.BorderBrush = New-CerBrush '#D9DEE3'; $wrap.BorderThickness = [System.Windows.Thickness]::new(0, 0, 0, 1); $wrap.Margin = [System.Windows.Thickness]::new(0, 0, 0, 6 * $scale)
    $wrap.Child = $g
    return $wrap
}
function Show-OXlsxPreview($panel, $spec, $Look = 'AUTO', [int]$Firm = 0) {
    if ($null -eq $panel) { return }
    $lk = $(if ($Look -is [string] -and $Look -eq 'AUTO') { $TblLook } else { $Look })
    $panel.Children.Clear()
    $br = { param([string]$hex) $b = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($hex)); $b.Freeze(); return $b }
    $heads = [string[]]$spec.Heads
    $n = $heads.Count
    if ($n -eq 0) { return }
    $wts = @($spec.W)
    if ($null -eq $spec.W -or $wts.Count -ne $n) { $wts = @(for ($i = 0; $i -lt $n; $i++) { if ($i -eq 1 -and $n -gt 2) { 2.0 } else { 1.0 } }) }
    $outer = New-Object System.Windows.Controls.Border
    $outer.CornerRadius = New-Object System.Windows.CornerRadius(4); $outer.BorderThickness = New-Object System.Windows.Thickness(1)
    $outer.Background = (& $br '#FFFFFF'); $outer.ClipToBounds = $true
    $outer.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $sp = New-Object System.Windows.Controls.StackPanel
    $outer.Child = $sp
    if ($Firm -gt 0) { $fp = New-CerFirmPreview 1.0; $fp.Margin = [System.Windows.Thickness]::new(6, 6, 6, 4); [void]$sp.Children.Add($fp) }      # 3.74.0
    $numRx = '^[-+]?[\d\.,]+( ?%)?$'
    $sepC = $(if ($null -ne $lk -and $lk.Linije -ne 'BEZ') { $lk.Grid } else { '#E6E6E6' })
    $vert = ($null -ne $lk -and $lk.Linije -eq 'MREZA')
    $script:xPrevZ = 0
    $line = {
        param($vals, [string]$bg, [bool]$bold, [double]$h, [string]$span, [string]$fg = '#222222', [string]$lc = '', [double]$lw = 1)
        $b = New-Object System.Windows.Controls.Border
        if ($bg -eq 'Z') { $bg = $(if ($null -ne $lk -and $lk.Zebra -and $script:xPrevZ % 2 -eq 1) { $lk.ZebraBg } else { '#FFFFFF' }); $script:xPrevZ++ }
        $b.Height = $h; $b.Background = (& $br $bg)
        $b.BorderBrush = (& $br $(if ($lc) { $lc } else { $sepC })); $b.BorderThickness = New-Object System.Windows.Thickness(0, 0, 0, $lw)
        $g = New-Object System.Windows.Controls.Grid
        foreach ($x in $wts) { $cd = New-Object System.Windows.Controls.ColumnDefinition; $cd.Width = New-Object System.Windows.GridLength([double]$x, [System.Windows.GridUnitType]::Star); [void]$g.ColumnDefinitions.Add($cd) }
        if ($span) { $cells = @($span) } elseif ($null -ne $vals) { $cells = @($vals) } else { $cells = @() }      # bez $( ): jedan tekst ostaje niz
        # 4.13.0: kolona u svojoj boji (gradovi) - zaglavlje puna boja, iznosi svijetla nijansa
        if ($null -ne $spec.ColHex -and -not $span -and $cells.Count) {
            for ($i = 0; $i -lt $n; $i++) {
                $ch = [string]$spec.ColHex[$i]; if (-not $ch) { continue }
                $rc = New-Object System.Windows.Shapes.Rectangle
                $rc.Fill = (& $br $(if ($h -eq 20) { $ch } else { Get-TblMix $ch '#FFFFFF' $(if ($bold) { 0.82 } else { 0.92 }) })); [System.Windows.Controls.Grid]::SetColumn($rc, $i); [void]$g.Children.Add($rc)
            }
        }
        for ($i = 0; $i -lt [Math]::Min($cells.Count, $n); $i++) {
            $t = New-Object System.Windows.Controls.TextBlock
            $t.Text = [string]$cells[$i]; $t.FontSize = 10.5; $t.VerticalAlignment = 'Center'; $t.TextTrimming = 'CharacterEllipsis'
            $t.Margin = New-Object System.Windows.Thickness(6, 0, 6, 0); $t.Foreground = (& $br $fg)
            if ($bold) { $t.FontWeight = 'SemiBold' }
            if ($null -ne $spec.ColHex -and $h -eq 20 -and $spec.ColHex[$i]) { $t.Foreground = (& $br '#FFFFFF') }
            if (-not $span -and $i -gt 0 -and $t.Text -match $numRx) { $t.TextAlignment = 'Right' }
            if ($span) { [System.Windows.Controls.Grid]::SetColumnSpan($t, $n) } else { [System.Windows.Controls.Grid]::SetColumn($t, $i) }
            [void]$g.Children.Add($t)
        }
        if ($vert -and -not $span) { for ($i = 1; $i -lt $n; $i++) { $vl = New-Object System.Windows.Shapes.Rectangle; $vl.Width = 1; $vl.HorizontalAlignment = 'Left'; $vl.Fill = (& $br $lk.Grid); [System.Windows.Controls.Grid]::SetColumn($vl, $i); [void]$g.Children.Add($vl) } }
        $b.Child = $g
        [void]$sp.Children.Add($b)
    }
    $gpal = Get-TblGroupPal $lk -Hex                                             # 4.3.0: tema i za grupe
    $pal = { param([int]$k, [int]$j) return [string]$gpal[$k % $gpal.Count][$j] }
    if ($null -ne $lk) { & $line $heads $(if ($lk.HeadBg) { $lk.HeadBg } else { '#FFFFFF' }) $true 20 '' $lk.HeadFg $lk.HeadLine $(if ($lk.HeadLineW -ge 1.5) { 2 } else { 1 }) }
    else { & $line $heads '#F7931D' $true 20 '' }
    $mode = [string]$spec.Mode
    $groups = @($spec.Groups)
    $gap = [Math]::Max(1, [Math]::Min(2, [int]$(if ($spec.Gap) { $spec.Gap } else { 1 })))
    $titleRow = ($null -eq $spec.TitleRow -or [bool]$spec.TitleRow)
    if ($mode -eq 'GRUPE' -and $groups.Count -gt 0) {
        for ($k = 0; $k -lt $groups.Count; $k++) {
            $grp = $groups[$k]
            if ($k -gt 0) { for ($i = 0; $i -lt $gap; $i++) { & $line $null '#FFFFFF' $false 8 '' } }
            $p0 = $(if ($grp.Hex) { Get-TblMix $grp.Hex '#FFFFFF' 0.9 } else { & $pal $k 0 }); $p1 = $(if ($grp.Hex) { Get-TblMix $grp.Hex '#FFFFFF' 0.62 } else { & $pal $k 1 })      # 4.13.0
            if ($titleRow) { & $line $null $p1 $true 18 ([string]$grp.Title) }
            foreach ($rw in @($grp.Rows)) { & $line $rw $p0 $false 16 '' }
            if ($null -ne $grp.Sub) { & $line $grp.Sub $p1 $true 16 '' }
        }
        if ($spec.More) { & $line $null '#FFFFFF' $false 14 '   …' }
        if ($null -ne $spec.Total) { & $line $null '#FFFFFF' $false 8 ''; & $line $spec.Total '#F2F2F2' $true 17 '' }
    } elseif ($mode -eq 'BANDS' -and $groups.Count -gt 0) {
        foreach ($grp in $groups) {
            & $line $null '#FFFFFF' $true 16 ([string]$grp.Title)
            foreach ($rw in @($grp.Rows)) { & $line $rw '#FFFFFF' $false 16 '' }
            if ($null -ne $grp.Sub) { & $line $grp.Sub '#FFFFFF' $true 16 '' }
            & $line $null '#FFFFFF' $false 10 ''
        }
        if ($null -ne $spec.Total) { & $line $spec.Total '#F2F2F2' $true 17 '' }
    } elseif ($mode -eq 'KARTICE' -and $groups.Count -gt 0) {
        $grp = $groups[0]
        foreach ($rw in @($grp.Rows)) { & $line $rw 'Z' $false 16 '' }
        if ($null -ne $grp.Sub) { & $line $grp.Sub '#F2F2F2' $true 17 '' }
    } else {
        foreach ($rw in @($spec.Rows)) { & $line $rw 'Z' $false 16 '' }
        if ($spec.More) { & $line $null '#FFFFFF' $false 14 '   …' }
        if ($null -ne $spec.Total) { & $line $spec.Total '#F2F2F2' $true 17 '' }
    }
    # jezicci listova: kartice = grupe (prve 3) i list sa zbirom; inace jedan list; uz to Sumarno / Analitika
    $tabs = New-Object System.Collections.ArrayList
    if ($mode -eq 'KARTICE' -and $groups.Count -gt 0) {
        for ($k = 0; $k -lt [Math]::Min(3, $groups.Count); $k++) { [void]$tabs.Add(@{ T = [string]$groups[$k].Name; C = (& $pal $k 1); Bg = $(if ($k -eq 0) { '#FFFFFF' } else { (& $pal $k 0) }) }) }
        if ($groups.Count -gt 3 -or $spec.More) { [void]$tabs.Add(@{ T = '…'; C = '#F3F3F3'; Bg = '#F3F3F3' }) }
        if ($spec.SumTab) { [void]$tabs.Add(@{ T = [string]$spec.SumTab; C = '#BDBDBD'; Bg = '#F3F3F3' }) }
    } else { [void]$tabs.Add(@{ T = $(if ($spec.Sheet) { [string]$spec.Sheet } else { 'Podaci' }); C = '#217346'; Bg = '#FFFFFF' }) }
    foreach ($x in @($spec.Extra)) { if ($x) { [void]$tabs.Add(@{ T = [string]$x; C = '#BDBDBD'; Bg = '#F3F3F3' }) } }
    $wp = New-Object System.Windows.Controls.WrapPanel
    $wp.Background = (& $br '#F3F3F3')
    for ($k = 0; $k -lt $tabs.Count; $k++) {
        $tb = New-Object System.Windows.Controls.Border
        $tb.Background = (& $br $tabs[$k].Bg); $tb.BorderBrush = (& $br $tabs[$k].C); $tb.BorderThickness = New-Object System.Windows.Thickness(0, 0, 0, 3)
        $tb.Padding = New-Object System.Windows.Thickness(10, 3, 10, 3); $tb.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0)
        $tt = New-Object System.Windows.Controls.TextBlock
        $tt.Text = $tabs[$k].T; $tt.FontSize = 10.5; $tt.Foreground = (& $br '#222222')
        if ($k -eq 0) { $tt.FontWeight = 'SemiBold' }
        $tb.Child = $tt
        [void]$wp.Children.Add($tb)
    }
    [void]$sp.Children.Add($wp)
    [void]$panel.Children.Add($outer)
    if ($spec.Note) {
        $nt = New-Object System.Windows.Controls.TextBlock
        $nt.Text = [string]$spec.Note; $nt.FontSize = 11; $nt.TextWrapping = 'Wrap'; $nt.Margin = New-Object System.Windows.Thickness(2, 6, 0, 0)
        $nt.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$panel.Children.Add($nt)
    }
}

# ---------- polje za e-mail adrese (Primaoci / CC / BCC) - standard za cijelu aplikaciju ----------
# Adrese su cipovi (ime iz Kontakata, adresa u opisu, x brise). Kucanje nudi kolege iz Kontakata (ime, adresa, sektor,
# funkcija); strelica ili taster dolje otvara cijeli spisak. Adresa koje nema u Kontaktima se upise i potvrdi Enterom,
# zarezom ili tacka-zarezom. Backspace u praznom polju brise zadnju adresu, Esc zatvara spisak.
$MailInputTpl = [Windows.Markup.XamlReader]::Parse('<ControlTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml" TargetType="TextBox"><ScrollViewer x:Name="PART_ContentHost" Focusable="False" VerticalAlignment="Center" HorizontalScrollBarVisibility="Hidden" VerticalScrollBarVisibility="Hidden"/></ControlTemplate>')
$MailItemTpl = [Windows.Markup.XamlReader]::Parse('<DataTemplate xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation"><StackPanel Margin="6,4"><TextBlock Text="{Binding Ime}" FontWeight="SemiBold"/><TextBlock Text="{Binding Opis}" FontSize="11.5" Opacity="0.7"/></StackPanel></DataTemplate>')
$MailEmailRx = '^[^@\s<>,;]+@[^@\s<>,;]+\.[^@\s<>,;]+$'

# Kolege sa e-mail adresom iz Kontakata (dbo._CerIT_Kontakti); kes 5 minuta. Bez tabele: prazan spisak (upis radi i dalje).
function Get-MailContacts($conn) {
    $key = "$($conn.Server)|$($conn.Database)"
    if ($null -ne $state.MailContacts -and $state.MailContactsKey -eq $key -and $state.MailContactsAt -gt (Get-Date).AddMinutes(-5)) { return , $state.MailContacts }
    $list = New-Object System.Collections.ArrayList
    try {
        Invoke-OSql $conn "SET NOCOUNT ON; IF OBJECT_ID('dbo._CerIT_Kontakti', 'U') IS NOT NULL SELECT acIme, acEmail, acFiksni, acFunkcija FROM dbo._CerIT_Kontakti WHERE acEmail <> N'' ORDER BY acIme;" @{} 'table' 30
        if ($state.ORes.Tables.Count -gt 0) {
            foreach ($r in $state.ORes.Tables[0].Rows) {
                $em = ([string]$r['acEmail']).Trim()
                if ($em -notmatch $MailEmailRx) { continue }
                $ime = ([string]$r['acIme']).Trim(); $sek = ([string]$r['acFiksni']).Trim(); $fn = ([string]$r['acFunkcija']).Trim()
                [void]$list.Add([pscustomobject]@{ Ime = $(if ($ime) { $ime } else { $em }); Email = $em
                                                   Opis = ((@($em, $sek, $fn) | Where-Object { $_ }) -join '  ·  ')
                                                   Trazi = (ConvertTo-CerSearch "$ime $em $sek $fn") })
            }
        }
    } catch { return , $list }                                   # greska (npr. upit u toku): prazan spisak, bez kesiranja
    $state.MailContacts = $list; $state.MailContactsKey = $key; $state.MailContactsAt = Get-Date
    return , $list
}
function New-MailBox($win, $slot, [string[]]$initial, $contacts) {
    $b = @{ Win = $win; Items = (New-Object System.Collections.ArrayList); Contacts = $contacts; PopClosed = [datetime]::MinValue }
    $bd = New-Object System.Windows.Controls.Border
    $bd.CornerRadius = New-Object System.Windows.CornerRadius(4); $bd.BorderThickness = New-Object System.Windows.Thickness(1)
    $bd.MinHeight = 36; $bd.Padding = New-Object System.Windows.Thickness(4, 2, 2, 2); $bd.Cursor = [System.Windows.Input.Cursors]::IBeam
    $bd.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'ControlBrush')
    $bd.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'ControlStrokeBrush')
    $g = New-Object System.Windows.Controls.Grid
    $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = New-Object System.Windows.GridLength(1, 'Star')
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = [System.Windows.GridLength]::Auto
    [void]$g.ColumnDefinitions.Add($c0); [void]$g.ColumnDefinitions.Add($c1)
    $wrap = New-Object System.Windows.Controls.WrapPanel; $wrap.VerticalAlignment = 'Center'
    $in = New-Object System.Windows.Controls.TextBox
    $in.Template = $MailInputTpl; $in.MinWidth = 140; $in.MinHeight = 0; $in.Margin = New-Object System.Windows.Thickness(6, 4, 2, 4)
    $in.Background = [System.Windows.Media.Brushes]::Transparent; $in.BorderThickness = New-Object System.Windows.Thickness(0)
    $in.VerticalAlignment = 'Center'
    $in.SetResourceReference([System.Windows.Controls.Control]::ForegroundProperty, 'TextBrush')
    $in.SetResourceReference([System.Windows.Controls.TextBox]::CaretBrushProperty, 'TextBrush')
    [void]$wrap.Children.Add($in)
    $chev = New-Object System.Windows.Controls.Button
    $chev.Style = $win.FindResource('IconButton'); $chev.Content = [string][char]0xE70D; $chev.FontSize = 11
    $chev.Width = 30; $chev.Height = 30; $chev.VerticalAlignment = 'Top'; $chev.Margin = New-Object System.Windows.Thickness(2, 1, 0, 0)
    $chev.ToolTip = 'Kolege iz Kontakata'; $chev.Cursor = [System.Windows.Input.Cursors]::Hand
    [System.Windows.Controls.Grid]::SetColumn($chev, 1)
    [void]$g.Children.Add($wrap); [void]$g.Children.Add($chev)
    $bd.Child = $g
    # spisak kolega (Popup u stablu prozora - boje teme vaze)
    $pop = New-Object System.Windows.Controls.Primitives.Popup
    $pop.PlacementTarget = $bd; $pop.Placement = 'Bottom'; $pop.StaysOpen = $false; $pop.AllowsTransparency = $true
    $pb = New-Object System.Windows.Controls.Border
    $pb.CornerRadius = New-Object System.Windows.CornerRadius(6); $pb.BorderThickness = New-Object System.Windows.Thickness(1)
    $pb.Padding = New-Object System.Windows.Thickness(4); $pb.Margin = New-Object System.Windows.Thickness(0, 4, 0, 8)
    $pb.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardBrush')
    $pb.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $lst = New-Object System.Windows.Controls.ListBox
    $lst.MaxHeight = 260; $lst.BorderThickness = New-Object System.Windows.Thickness(0); $lst.Background = [System.Windows.Media.Brushes]::Transparent
    $lst.ItemTemplate = $MailItemTpl
    [System.Windows.Controls.ScrollViewer]::SetHorizontalScrollBarVisibility($lst, 'Disabled')
    $pb.Child = $lst; $pop.Child = $pb
    [void]$g.Children.Add($pop)
    $slot.Content = $bd
    $b.Border = $bd; $b.Wrap = $wrap; $b.Input = $in; $b.Pop = $pop; $b.List = $lst; $b.Chev = $chev
    foreach ($o in @($bd, $in, $lst, $chev, $pop)) { $o.Tag = $b }
    # klik u prazan dio polja -> kursor u polje za upis
    $bd.Add_MouseLeftButtonUp({ param($s, $e) if (-not $s.Tag.Input.IsKeyboardFocused) { [void]$s.Tag.Input.Focus() } })
    $bd.Add_IsKeyboardFocusWithinChanged({
        param($s, $e)
        $s.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, $(if ($s.IsKeyboardFocusWithin) { 'AccentBrush' } else { 'ControlStrokeBrush' }))
        if (-not $s.IsKeyboardFocusWithin -and -not $s.Tag.Pop.IsOpen) { Submit-MailInput $s.Tag -OnlyEmails }      # izlaz iz polja: upisana adresa postaje cip
    })
    $in.Add_TextChanged({
        param($s, $e)
        if ($s.Text -match '[,;]') { Submit-MailInput $s.Tag; return }
        Update-MailSuggest $s.Tag $false
    })
    $in.Add_PreviewKeyDown({
        param($s, $e)
        $b = $s.Tag
        switch ([string]$e.Key) {
            'Down'   { $e.Handled = $true; if (-not $b.Pop.IsOpen) { Update-MailSuggest $b $true } elseif ($b.List.SelectedIndex -lt $b.List.Items.Count - 1) { $b.List.SelectedIndex++; $b.List.ScrollIntoView($b.List.SelectedItem) } }
            'Up'     { if ($b.Pop.IsOpen) { $e.Handled = $true; if ($b.List.SelectedIndex -gt 0) { $b.List.SelectedIndex--; $b.List.ScrollIntoView($b.List.SelectedItem) } } }
            'Return' { $e.Handled = $true; if ($b.Pop.IsOpen -and $null -ne $b.List.SelectedItem) { Add-MailContact $b $b.List.SelectedItem } else { Submit-MailInput $b -OnlyEmails; if ($s.Text) { Update-MailSuggest $b $true } } }
            'Tab'    { if ($b.Pop.IsOpen -and $null -ne $b.List.SelectedItem -and $s.Text.Trim()) { Add-MailContact $b $b.List.SelectedItem } else { Submit-MailInput $b -OnlyEmails }; $b.Pop.IsOpen = $false }
            'Escape' { if ($b.Pop.IsOpen) { $e.Handled = $true; $b.Pop.IsOpen = $false } }
            'Back'   { if (-not $s.Text -and $b.Items.Count -gt 0) { $e.Handled = $true; Remove-MailChip $b $b.Items[$b.Items.Count - 1] } }
        }
    })
    $lst.Add_PreviewMouseLeftButtonUp({
        param($s, $e)
        $it = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.ListBoxItem])
        if ($null -ne $it) { Add-MailContact $s.Tag $it.DataContext }
    })
    $chev.Add_Click({
        param($s, $e)
        $b = $s.Tag
        if (([datetime]::Now - $b.PopClosed).TotalMilliseconds -lt 300) { return }       # klik dok je otvoren: samo zatvori
        Update-MailSuggest $b $true; [void]$b.Input.Focus()
    })
    $pop.Add_Closed({ param($s, $e) $s.Tag.PopClosed = [datetime]::Now })
    $pop.Add_Opened({ param($s, $e) $s.Child.Width = [Math]::Max(280, $s.Tag.Border.ActualWidth) })
    foreach ($a in @($initial)) { Add-MailChip $b ([string]$a) }
    return $b
}
function Find-MailContact($b, [string]$email) {
    foreach ($c in $b.Contacts) { if ($c.Email -ieq $email) { return $c } }
    return $null
}
function Add-MailChip($b, [string]$addr) {
    $addr = $addr.Trim().Trim(',', ';', '<', '>').Trim()
    if (-not $addr) { return }
    foreach ($i in $b.Items) { if ($i.Email -ieq $addr) { return } }                  # vec dodata
    $ok = $addr -match $MailEmailRx
    $c = Find-MailContact $b $addr
    $it = @{ Email = $addr; Name = $(if ($c) { $c.Ime } else { '' }); Ok = $ok; Chip = $null }
    $chip = New-Object System.Windows.Controls.Border
    $chip.CornerRadius = New-Object System.Windows.CornerRadius(12); $chip.Padding = New-Object System.Windows.Thickness(10, 2, 2, 2)
    $chip.Margin = New-Object System.Windows.Thickness(2, 2, 2, 2); $chip.Cursor = [System.Windows.Input.Cursors]::Arrow
    if ($ok) { $chip.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'AccentSoftBrush') }
    else { $chip.Background = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString('#40E5484D')) }
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
    $tb = New-Object System.Windows.Controls.TextBlock
    $tb.Text = $(if ($it.Name) { $it.Name } else { $addr }); $tb.FontSize = 12.5; $tb.VerticalAlignment = 'Center'
    $chip.ToolTip = $(if (-not $ok) { "$addr - ovo nije ispravna e-mail adresa" } elseif ($it.Name) { $addr } else { "$addr (nije u Kontaktima)" })
    $x = New-Object System.Windows.Controls.Button
    $x.Style = $b.Win.FindResource('IconButton'); $x.Content = [string][char]0xE711; $x.FontSize = 8.5
    $x.Width = 20; $x.Height = 20; $x.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0); $x.ToolTip = 'Ukloni'
    $x.Tag = @{ B = $b; It = $it }
    $x.Add_Click({ param($s, $e) Remove-MailChip $s.Tag.B $s.Tag.It; [void]$s.Tag.B.Input.Focus() })
    [void]$sp.Children.Add($tb); [void]$sp.Children.Add($x)
    $chip.Child = $sp
    $it.Chip = $chip
    $b.Wrap.Children.Insert($b.Wrap.Children.Count - 1, $chip)                         # ispred polja za upis
    [void]$b.Items.Add($it)
}
function Remove-MailChip($b, $it) {
    $b.Wrap.Children.Remove($it.Chip)
    $b.Items.Remove($it)
}
function Add-MailContact($b, $c) {
    if ($null -eq $c) { return }
    Add-MailChip $b $c.Email
    $b.Input.Text = ''; $b.Pop.IsOpen = $false
    [void]$b.Input.Focus()
}
# Upisani tekst -> cipovi. Adresa (sa @) postaje cip. Ime (bez @) iza zareza / tacka-zareza: ako odgovara tacno jednom
# kontaktu, dodaje se taj kontakt; inace ostaje u polju (nudi se spisak). -OnlyEmails: imena se ne pretrazuju (Enter, Tab).
function Submit-MailInput($b, [switch]$OnlyEmails) {
    $t = $b.Input.Text
    if (-not $t.Trim()) { return }
    $rest = New-Object System.Collections.ArrayList
    foreach ($part in ($t -split '[,;]+')) {
        $part = $part.Trim()
        if (-not $part) { continue }
        if ($part -match '@') { foreach ($p in ($part -split '\s+')) { if ($p) { Add-MailChip $b $p } }; continue }
        $hit = @()
        if (-not $OnlyEmails) { $q = ConvertTo-CerSearch $part; $hit = @($b.Contacts | Where-Object { $_.Trazi.Contains($q) }) }
        if ($hit.Count -eq 1) { Add-MailChip $b $hit[0].Email } else { [void]$rest.Add($part) }
    }
    $b.Input.Text = ($rest -join ' ')
    $b.Input.CaretIndex = $b.Input.Text.Length
    if ($b.Input.Text) { Update-MailSuggest $b $false }
}
function Update-MailSuggest($b, [bool]$all) {
    $q = ConvertTo-CerSearch $b.Input.Text.Trim()
    if (-not $all -and -not $q) { $b.Pop.IsOpen = $false; return }
    $have = @{}; foreach ($i in $b.Items) { $have[$i.Email.ToLower()] = $true }
    $list = @($b.Contacts | Where-Object { -not $have.ContainsKey($_.Email.ToLower()) -and (-not $q -or $_.Trazi.Contains($q)) } | Select-Object -First 80)
    $b.List.ItemsSource = $list
    if ($list.Count -gt 0) { $b.Pop.IsOpen = $true; $b.List.SelectedIndex = 0 } else { $b.Pop.IsOpen = $false }
}
# Sve adrese polja (cipovi + upisano, a jos nepotvrdjeno)
function Get-MailBoxAddrs($b) {
    $all = New-Object System.Collections.ArrayList
    foreach ($i in $b.Items) { [void]$all.Add($i.Email) }
    foreach ($p in ($b.Input.Text -split '[,;\s]+')) { if ($p -match '@' -and -not ($all -contains $p)) { [void]$all.Add($p) } }
    return , $all
}
function Get-MailDefaults([string]$key) { return @(([string]$state.IniSaved[$key]) -split '[,;\s]+' | Where-Object { $_ }) }

# ---------- standardni prozor "Posalji na e-mail" (cijela aplikacija) ----------
# Salje server (Posalji-Izvjestaje.ps1, zahtjev PRILOG u dbo._Izvjestaji_Zahtjevi). $o:
#   Title (naziv za log i naslov), Head, Info, Body, Ext ('xlsx' / 'pdf'), Sheet, Owner, Conn, Status,
#   Make = { param($path, $m) ... } pravi prilog u $path u trenutku slanja (podaci kakvi su tada prikazani).
# Primaoci / CC / BCC: cipovi sa predlozima iz Kontakata; podrazumijevane adrese su iz Podesavanja - E-mail (config.ini).
# 3.30.0: prozor stalne velicine (sadrzaj se pomjera), Excel prilog tabele se pravi u pozadini (prozor ne koci),
# "Pregled priloga" otvara prilog prije slanja, a poslije upisa zahtjeva prozor se zatvara odmah - rezultat slanja stize
# kao obavjestenje (server ga obradi za par sekundi). Ako slanje ne uspije, adrese i naslov se vrate pri sljedecem otvaranju.
$sqlRepSrvInfo = Get-CerText 'sql\RepSrvInfo.sql'
$sqlMailBrand  = Get-CerText 'sql\MailBrand.sql'
$sqlMailStock  = Get-CerText 'sql\MailStock.sql'
$sqlMailSupplier = Get-CerText 'sql\MailSupplier.sql'
$MailNoValue   = 'Bez vrijednosti (broj redova)'
$XlsxPrevCulture = [System.Globalization.CultureInfo]::GetCultureInfo('de-DE')     # pregled tabele: 1.234,56 kao u Excelu

function Show-MailDialog($o) {
    $w = New-WpfWindow $mailXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $o.Owner)
    $m = @{ Win = $w; Conn = $o.Conn; Title = $o.Title; Ext = $(if ($o.Ext) { $o.Ext } else { 'xlsx' }); Make = $o.Make; Data = $o.Data; Sheet = $o.Sheet
            Sent = $false; Result = ''; Busy = $false; Watch = $null }
    foreach ($n in @('MlHead', 'MlInfo', 'MlContactsInfo', 'MlTo', 'MlCc', 'MlBcc', 'MlSubject', 'MlBody', 'MlFileLabel', 'MlFile', 'MlStatus', 'MlSend', 'MlPreview',
                     'MlOptCard', 'MlLayout', 'MlGroupCol', 'MlValCol', 'MlAna', 'MlSum', 'MlTot', 'MlOptHint', 'MlPicPanel', 'MlPicSize', 'MlPicHint',
                     'MlColGap', 'MlColR', 'MlOptScroll', 'MlObjPanel', 'MlObjHost', 'MlPrevHost', 'ExSplit', 'ExSplitLbl', 'ExSplitHint', 'ExSplitName', 'MlFilesNote',
                     'MlOptTitle', 'MlFmtSeg', 'MlFmtPdf', 'MlFmtXlsx', 'MlFmtBoth', 'MlFmtOrientPanel', 'MlFmtOrient', 'MlFmtHint', 'MlLayPanel',
                     'MlPrevHead', 'MlPrevLabel', 'MlPrevSwitch', 'MlPrevPdf', 'MlPrevXls', 'MlTblHost')) { $m[$n] = $w.FindName($n) }
    $state.MailDlg = $m
    $now = Get-Date
    # neuspjelo slanje iste tabele: adrese, naslov i poruka se vrate
    $retry = $null
    if ($null -ne $state.MailRetry -and $state.MailRetry.ContainsKey([string]$o.Title)) { $retry = $state.MailRetry[[string]$o.Title]; $state.MailRetry.Remove([string]$o.Title) }
    $contacts = Get-MailContacts $o.Conn
    $m.MlHead.Text = $(if ($o.Head) { $o.Head } else { 'Pošalji na e-mail' })
    $m.MlInfo.Text = [string]$o.Info + ' Mejl šalje server sa naloga za izvještaje; zapis ostaje u logu Izvještaja (Cer IT).'
    $m.MlContactsInfo.Text = $(if ($contacts.Count) { "kucaj ime ili adresu - $($contacts.Count) kolega iz Kontakata" } else { 'upiši adresu i potvrdi Enterom' })
    if ($null -ne $retry) {
        $m.To = New-MailBox $w $m.MlTo ([string[]]$retry.To) $contacts
        $m.Cc = New-MailBox $w $m.MlCc ([string[]]$retry.Cc) $contacts
        $m.Bcc = New-MailBox $w $m.MlBcc ([string[]]$retry.Bcc) $contacts
        $m.MlSubject.Text = [string]$retry.Subject
        $m.MlBody.Text = [string]$retry.Body
    } else {
        $m.To = New-MailBox $w $m.MlTo (Get-MailDefaults 'Operacije/EmailPrimaoci') $contacts
        $m.Cc = New-MailBox $w $m.MlCc (Get-MailDefaults 'Operacije/EmailCc') $contacts
        $m.Bcc = New-MailBox $w $m.MlBcc (Get-MailDefaults 'Operacije/EmailBcc') $contacts
        $m.MlSubject.Text = "$($o.Title) - $($now.ToString('dd.MM.yyyy'))"
        $m.MlBody.Text = [string]$o.Body
    }
    $m.MlFileLabel.Text = $(if ($m.Ext -eq 'pdf') { 'Naziv PDF fajla' } else { 'Naziv Excel fajla' })
    $m.MlFile.Text = (((("{0}_{1}" -f $o.Title, $now.ToString('yyyy-MM-dd_HHmm')) -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_')) + '.' + $m.Ext)
    foreach ($tb in @($m.MlSubject, $m.MlFile)) { Add-OClearButton $tb $w }
    $opts = ($null -ne $o.Data -and $m.Ext -eq 'xlsx')
    if ($opts) { Initialize-MailOptions $m }
    if ($opts -and $m.OptOn) { Initialize-ExportSplit $m }          # 3.46.0: poseban prilog za svaku vrijednost
    elseif ($null -ne $m.ExSplit) { foreach ($x in @($m.ExSplit, $m.ExSplitLbl)) { Show-Visible $x $false } }
    if ($opts) { Initialize-MailFormat $m }                          # 3.63.0: PDF, Excel ili oba
    if ($null -eq $o.Make) { $m.MlPreview.Visibility = 'Collapsed' }
    $m.MlPreview.ToolTip = Get-MailPrevTip $m
    # stalna visina (ne skace dok se dodaju adrese); ako ne stane na ekran, sadrzaj se pomjera. 3.32.0: sa izgledom priloga
    # dvije kolone (desno izgled i pregled tabele), inace jedna
    $wa = Get-WindowWorkArea $o.Owner
    $two = ($opts -and $m.MlOptCard.Visibility -eq 'Visible')                       # 3.63.0: uz tabelu uvijek (izbor formata)
    if ($two) { $w.Width = [Math]::Max(900, [Math]::Min(1260, $wa.Width - 40)); $w.MinWidth = 900 }
    else { $m.MlColGap.Width = New-Object System.Windows.GridLength(0); $m.MlColR.Width = New-Object System.Windows.GridLength(0); $m.MlOptScroll.Visibility = 'Collapsed' }
    $w.Height = [Math]::Max(460, [Math]::Min($(if ($two) { 820 } else { 680 }), $wa.Height - 40))
    if ($null -ne $retry) { Set-Msg $m.MlStatus "Prethodno slanje nije uspjelo: $($retry.Why) Adrese, naslov i poruka su vraćeni - provjeri i pošalji ponovo." 'err' -NoToast }
    $m.MlSend.Add_Click({ Invoke-MailSend })
    $m.MlPreview.Add_Click({ Invoke-MailPreview })
    $w.Add_Closing({ param($s, $e) if ($null -ne $state.MailDlg -and $state.MailDlg.Busy) { $e.Cancel = $true; $state.PicStop = $true } })     # prilog se pravi: prvo prekid
    $w.Add_ContentRendered({ $d = $state.MailDlg; if ($d.To.Items.Count -eq 0) { [void]$d.To.Input.Focus() } else { [void]$d.MlSend.Focus() } })
    [void]$w.ShowDialog()
    $state.MailDlg = $null
    if ($m.Sent) {
        Set-Msg $o.Status $m.Result 'text' -NoToast
        Show-Toast $m.Result 'info' $o.Owner 'Mejl je predat serveru'
        if ($null -ne $m.Watch) { $m.Watch.Status = $o.Status; $m.Watch.Owner = $o.Owner; Start-MailWatch $m.Watch }
    }
}
# Izgled Excel priloga za tabelu iz aplikacije: obicna ili grupe po koloni, Analitika, Sumarno, red UKUPNO.
# Kolona: tekstualne i datumske kolone tabele; uz Ident i Brend (atribut artikla) i Objekti (zaliha artikla po objektu).
# Vrijednost je iskljuciva (broj redova) i vazi samo za analitiku i sumarnu tabelu (3.30.0). Izbor se pamti po tabeli
# dok je Cer IT otvoren.
function Initialize-MailOptions($m) {
    # 3.72.0: izgled tabele - isti izbor kao u Podesavanjima (pamti se za sve tabele iz Cer IT-a)
    if ($null -ne $m.MlTblHost -and $null -eq $m.TblPick) {
        $m.TblPick = New-CerTblPicker $m.MlTblHost { Save-CerTblPref $state.MailDlg.TblPick; Update-MailPreview $state.MailDlg }
        Set-CerTblPick $m.TblPick $TblLook
    }
    $heads = [string[]]$m.Data.Heads
    $kinds = $m.Data.Kinds
    if ($null -eq $kinds) { $kinds = Get-GenColKinds $heads $m.Data.Rows }
    $m.Kinds = [string[]]$kinds
    $m.GroupKeys = New-Object System.Collections.ArrayList
    for ($c = 0; $c -lt $heads.Count; $c++) { if ($m.Kinds[$c] -ne 'num' -and $m.Kinds[$c] -ne 'img') { [void]$m.GroupKeys.Add(@{ Kind = 'col'; Idx = $c; Text = $heads[$c] }) } }
    # primarna klasifikacija (3.35.2): krovni nivo klasifikacije artikla (P01-01-01 -> P01), kao Grupa klasifikacije u izvjestajima -
    # samo za grupisanje (nova kolona ne ide u tabelu). Klasifikacija iz tabele i kad kolona nije prikazana; inace iz prikazane kolone.
    $kc = -1
    for ($c = 0; $c -lt $heads.Count; $c++) { if ($m.Kinds[$c] -ne 'num' -and $heads[$c] -match '^(?i)\s*klasifikacija') { $kc = $c; break } }
    if ($m.Data -is [hashtable] -and $null -eq $m.Data.Klas -and $kc -ge 0) {
        $m.Data.Klas = [string[]]@(foreach ($vals in $m.Data.Rows) { $v = $vals[$kc]; if ($null -eq $v -or $v -is [System.DBNull]) { '' } else { ([string]$v).Trim() } })
    }
    if ($null -ne $m.Data.Klas -and @($heads | Where-Object { $_ -match '^(?i)\s*primarna klasifikacija' }).Count -eq 0) {
        $at = $m.GroupKeys.Count
        for ($i = 0; $i -lt $m.GroupKeys.Count; $i++) { if ($m.GroupKeys[$i].Idx -eq $kc -and $kc -ge 0) { $at = $i + 1; break } }
        $m.GroupKeys.Insert($at, @{ Kind = 'klas1'; Idx = $kc; Text = 'Primarna klasifikacija (P01, P02...)' })
    }
    if ($null -ne $m.Data.Idents -and $null -ne $m.Conn) {
        if (@($heads | Where-Object { $_ -match '^(?i)\s*brend\s*$' }).Count -eq 0) { [void]$m.GroupKeys.Add(@{ Kind = 'brend'; Idx = -1; Text = 'Brend (atribut artikla)' }) }
        if (@($heads | Where-Object { $_ -match '(?i)dobavlja' }).Count -eq 0) { [void]$m.GroupKeys.Add(@{ Kind = 'dob'; Idx = -1; Text = 'Primarni dobavljač (šifarnik artikala)' }) }      # 3.32.0
        [void]$m.GroupKeys.Add(@{ Kind = 'obj'; Idx = -1; Text = 'Objekti (zaliha po objektu)' })
    }
    if ($m.GroupKeys.Count -eq 0) { return }
    foreach ($t in @('Obična tabela', 'Grupe po koloni (svaka svojom bojom)', 'Kartice po koloni (svaka grupa na svom listu)')) { [void]$m.MlLayout.Items.Add($t) }
    foreach ($g in $m.GroupKeys) { [void]$m.MlGroupCol.Items.Add($g.Text) }
    # podrazumijevano: kolona klasifikacije (ili slicna); vrijednost iskljucena - bira se po potrebi
    $gDef = 0
    foreach ($rx in @('klasifikac', 'brend|proizvo|objekat|kupac|status|vrsta|sektor|grupa', '.')) {
        $hit = @(for ($i = 0; $i -lt $m.GroupKeys.Count; $i++) { if ($m.GroupKeys[$i].Kind -eq 'col' -and $m.GroupKeys[$i].Text -match "(?i)$rx") { $i } })
        if ($hit.Count -gt 0) { $gDef = $hit[0]; break }
    }
    $mem = $null
    if ($null -ne $state.MailOptMem) { $mem = $state.MailOptMem[$m.Title] }
    $m.MlLayout.SelectedIndex = 0; $m.MlGroupCol.SelectedIndex = $gDef
    $valWant = ''
    if ($null -ne $mem) {
        $m.MlLayout.SelectedIndex = [int]$mem.Layout
        $gi = [array]::IndexOf([string[]]@($m.MlGroupCol.Items), [string]$mem.Group); if ($gi -ge 0) { $m.MlGroupCol.SelectedIndex = $gi }
        $valWant = [string]$mem.Val
        $m.MlAna.IsChecked = [bool]$mem.Ana; $m.MlSum.IsChecked = [bool]$mem.Sum; $m.MlTot.IsChecked = [bool]$mem.Tot
        $m.ObjMem = @($mem.Obj)                                              # izabrani objekti (3.32.0)
    }
    Update-MailValItems $m $valWant
    $m.MlLayout.Add_SelectionChanged({ Update-MailOptState $state.MailDlg })
    $m.MlGroupCol.Add_SelectionChanged({ $d = $state.MailDlg; Update-MailValItems $d ([string]$d.MlValCol.SelectedItem); Update-MailOptState $d })
    $m.MlValCol.Add_SelectionChanged({ Update-MailPreview $state.MailDlg })
    foreach ($cb in @($m.MlAna, $m.MlSum, $m.MlTot)) { $cb.Add_Checked({ Update-MailOptState $state.MailDlg }); $cb.Add_Unchecked({ Update-MailOptState $state.MailDlg }) }
    # slike artikala (3.37.0): velicina slike u celiji (ili bez slika)
    if ($null -ne $m.Data.Pics -and $null -ne $m.MlPicPanel) {
        $m.MlPicPanel.Visibility = 'Visible'
        $m.PicMiss = (Get-APicMissing ([string[]]$m.Data.Pics.List)).Count              # jednom (brzo), ne pri svakoj promjeni
        Initialize-APicSizeCombo $m.MlPicSize { $d = $state.MailDlg; if ($null -ne $d -and $null -ne $d.MlPicHint) { Update-MailPicHint $d; Update-MailPreview $d } }
        Update-MailPicHint $m
    }
    $m.OptOn = $true
    $m.MlOptCard.Visibility = 'Visible'
    Update-MailOptState $m
}
# izabrana velicina slika (px; 0 = bez slika); bez polja u prozoru - zapamcena
function Get-ExportPicPx($m) {
    if ($null -ne $m -and $null -ne $m.MlPicSize -and $null -ne $m.MlPicPanel -and $m.MlPicPanel.Visibility -eq 'Visible') { return (Get-APicSizeFromCombo $m.MlPicSize) }
    return (Get-APicPxSaved)
}
function Update-MailPicHint($m) {
    if ($null -eq $m.MlPicHint -or $null -eq $m.Data.Pics) { return }
    $m.MlPicHint.Text = Get-APicSizeHint (Get-ExportPicPx $m) @($m.Data.Pics.List).Count ([int]$m.PicMiss) -Mail:($null -ne $m.MlSend)
}
# Vrijednost: Bez vrijednosti (broj redova), brojcane kolone; uz kolonu Objekti i Zaliha u objektu
function Update-MailValItems($m, [string]$want) {
    $heads = [string[]]$m.Data.Heads
    $m.ValKeys = New-Object System.Collections.ArrayList
    [void]$m.ValKeys.Add(@{ Kind = 'none'; Idx = -1; Text = $MailNoValue })
    $g = Get-MailGroupKey $m
    if ($null -ne $g -and $g.Kind -eq 'obj') { [void]$m.ValKeys.Add(@{ Kind = 'objzal'; Idx = -1; Text = 'Zaliha u objektu' }) }
    for ($c = 0; $c -lt $heads.Count; $c++) { if ($m.Kinds[$c] -eq 'num') { [void]$m.ValKeys.Add(@{ Kind = 'col'; Idx = $c; Text = $heads[$c] }) } }
    $m.MlValCol.Items.Clear()
    foreach ($v in $m.ValKeys) { [void]$m.MlValCol.Items.Add($v.Text) }
    $vi = [array]::IndexOf([string[]]@($m.MlValCol.Items), $want)
    $m.MlValCol.SelectedIndex = [Math]::Max(0, $vi)
}
function Get-MailGroupKey($m) {
    if ($null -eq $m.GroupKeys -or $m.GroupKeys.Count -eq 0) { return $null }
    return $m.GroupKeys[[Math]::Max(0, $m.MlGroupCol.SelectedIndex)]
}
# Sta je ukljuceno: Kolona vazi za grupe, analitiku i sumarnu tabelu; Vrijednost samo za analitiku i sumarnu tabelu
function Update-MailOptState($m) {
    if ($null -eq $m -or $null -eq $m.GroupKeys -or $null -eq $m.ValKeys) { return }
    $xl = ((Get-MailFmt $m) -ne 'PDF')
    $grp = ($m.MlLayout.SelectedIndex -ge 1); $ana = ($m.MlAna.IsChecked -eq $true); $sum = ($xl -and $m.MlSum.IsChecked -eq $true)
    $m.MlGroupCol.IsEnabled = ($grp -or $ana -or $sum)
    $m.MlValCol.IsEnabled = ($ana -or $sum)
    $m.MlTot.IsEnabled = -not $grp
    $g = Get-MailGroupKey $m
    # objekti (3.32.0): za kolonu Objekti se biraju objekti - podrazumijevani (Podesavanja), svi ili po izboru
    $objOn = ($null -ne $g -and $g.Kind -eq 'obj' -and ($grp -or $ana -or $sum))
    if ($null -ne $m.MlObjPanel) {
        Show-Visible $m.MlObjPanel $objOn
        if ($objOn -and $null -eq $m.ObjPk) {
            $mem = @($m.ObjMem | Where-Object { $_ })
            $m.ObjPk = New-ORepObjPicker $m.Win $m.MlObjHost $(if ($mem.Count -gt 0) { 'LIST' } else { 'DEF' }) ([string[]]$mem) '' $m.Conn ([string[]]$StockWarehouses) { Update-MailPreview $state.MailDlg }
        }
    }
    $hint = 'Grupe: svaka vrijednost kolone svojom bojom sa naslovnim redom; Kartice: svaka vrijednost na svom listu Excela. Vrijednost (zbir brojčane kolone) važi za analitiku i sumarnu tabelu; bez nje se broje redovi.'
    if (-not ($grp -or $ana -or $sum)) { $hint = 'Obična tabela kako je prikazana. Za grupe, analitiku ili sumarnu tabelu izaberi Tabela / kvačice ispod - tada se biraju i Kolona i Vrijednost.' }
    elseif ($null -ne $g -and $g.Kind -eq 'klas1') { $hint += ' Primarna klasifikacija je krovni nivo (P01 iz P01-01-01); grupe se prave iz kolone Klasifikacija, a u tabeli ostaju samo kolone koje su u tabeli.' }
    elseif ($null -ne $g -and $g.Kind -eq 'brend') { $hint += ' Brend se dodaje kao kolona (atribut Brend iz šifarnika artikala).' }
    elseif ($null -ne $g -and $g.Kind -eq 'dob') { $hint += ' Primarni dobavljač se dodaje kao kolona (šifra i naziv iz šifarnika artikala).' }
    elseif ($null -ne $g -and $g.Kind -eq 'obj') {
        $hint += ' Po objektima: artikal se ponavlja za svaki izabrani objekat u kome ima zalihu, sa kolonama Objekat i Zaliha u objektu; artikli bez zalihe u izabranim objektima su na kraju.'
    }
    $m.MlOptHint.Text = $hint
    Update-MailPreview $m
}
# Izbor izgleda iz prozora: $null = obicna tabela bez dodataka. G / V = izabrana kolona i vrijednost.
function Get-MailOptions($m) {
    if ($null -eq $m.MlOptCard -or -not $m.OptOn -or $null -eq $m.GroupKeys -or $null -eq $m.ValKeys) { return $null }
    $grp = ($m.MlLayout.SelectedIndex -ge 1); $ana = ($m.MlAna.IsChecked -eq $true); $sum = ($m.MlSum.IsChecked -eq $true)
    $xl = ((Get-MailFmt $m) -ne 'PDF')                                       # 3.63.0: sumarna tabela je list Excela (3.64.0: analitika i u PDF-u)
    $v = $m.ValKeys[[Math]::Max(0, $m.MlValCol.SelectedIndex)]
    if (-not ($ana -or $sum)) { $v = $m.ValKeys[0] }
    $o = @{ Layout = @('', 'GRUPE', 'KARTICE')[[Math]::Max(0, [Math]::Min(2, $m.MlLayout.SelectedIndex))]; G = (Get-MailGroupKey $m); V = $v
            Analitika = $ana; Sumarno = ($sum -and $xl); Ukupno = (($m.MlTot.IsChecked -eq $true) -and -not $grp) }
    if ($null -eq $state.MailOptMem) { $state.MailOptMem = @{} }
    $objs = @($m.ObjMem | Where-Object { $_ })
    if ($null -ne $m.ObjPk) { $objs = Get-ORepObjPicked $m.ObjPk }
    $state.MailOptMem[$m.Title] = @{ Layout = $m.MlLayout.SelectedIndex; Group = [string]$m.MlGroupCol.SelectedItem; Val = [string]$m.MlValCol.SelectedItem
                                     Ana = $ana; Sum = $sum; Tot = ($m.MlTot.IsChecked -eq $true); Obj = @($objs) }
    if (-not $o.Layout -and -not $o.Analitika -and -not $o.Sumarno -and -not $o.Ukupno) { return $null }
    return $o
}

# ---------- Format priloga (3.63.0): PDF, Excel ili oba - kao u izvjestajima (Dokument u prilogu) ----------
$MailPdfAccent = '#D97F0F'                                               # Cerovo narandzasta (tamnija nijansa - citljiv tekst na bijelom)
# PDF / XLSX / OBA; bez izbora formata (drugi prozori) po nastavku priloga
function Get-MailFmt($m) {
    if ($null -eq $m) { return 'XLSX' }
    if ($m.FmtOn -and $null -ne $m.MlFmtPdf) {
        if ($m.MlFmtPdf.IsChecked -eq $true) { return 'PDF' }
        if ($m.MlFmtBoth.IsChecked -eq $true) { return 'OBA' }
        return 'XLSX'
    }
    if ([string]$m.Ext -eq 'pdf') { return 'PDF' }
    return 'XLSX'
}
function Get-MailPdfLand($m) { return ($null -eq $m.MlFmtOrient -or $m.MlFmtOrient.SelectedIndex -ne 1) }
# pregled: PDF (samo PDF, ili oba sa izabranim PDF-om) ili Excel
function Test-MailPrevPdf($m) {
    $f = Get-MailFmt $m
    if ($f -eq 'PDF') { return $true }
    return ($f -eq 'OBA' -and $null -ne $m.MlPrevPdf -and $m.MlPrevPdf.IsChecked -eq $true)
}
function Get-MailPrevTip($m) {
    $f = Get-MailFmt $m
    if ($f -eq 'PDF') { return 'Napravi PDF prilog i otvori ga - ovako će izgledati u mejlu' }
    if ($f -eq 'OBA') { return 'Napravi PDF i Excel prilog i otvori ih - ovako će izgledati u mejlu' }
    return 'Napravi Excel prilog sa izabranim izgledom i otvori ga - ovako će izgledati u mejlu'
}
# Naziv posiljaoca iz Podesavanja slanja (zaglavlje PDF-a desno, kao u izvjestajima); jednom po bazi
function Get-MailFirmName($conn) {
    if ($null -eq $conn) { return '' }
    $k = "$($conn.Server)/$($conn.Database)"
    if ($null -eq $state.MailFirm) { $state.MailFirm = @{} }
    if ($state.MailFirm.ContainsKey($k)) { return [string]$state.MailFirm[$k] }
    $f = ''
    try {
        Invoke-OSql $conn "SET NOCOUNT ON; IF COL_LENGTH('dbo._Izvjestaji_Postavke', 'acPosiljalacNaziv') IS NOT NULL EXEC (N'SELECT TOP 1 ISNULL(acPosiljalacNaziv, N'''') AS F FROM dbo._Izvjestaji_Postavke ORDER BY anId');" @{} 'table' 20
        if ($state.ORes.Tables.Count -gt 0 -and $state.ORes.Tables[0].Rows.Count -gt 0) { $f = ([string]$state.ORes.Tables[0].Rows[0]['F']).Trim() }
    } catch { $f = '' }
    $state.MailFirm[$k] = $f
    return $f
}
# Izbor formata u prozoru (samo tabela iz aplikacije): zapamcen u config.ini ([Izvoz] EmailFormat, EmailPdfStrana)
function Initialize-MailFormat($m) {
    if ($null -eq $m.MlFmtSeg) { return }
    $m.FmtOn = $true
    $m.MlOptCard.Visibility = 'Visible'
    Show-Visible $m.MlLayPanel ([bool]$m.OptOn)
    Show-Visible $m.MlPrevHead ([bool]$m.OptOn)
    foreach ($t in @('Položena (šira tabela)', 'Uspravna')) { [void]$m.MlFmtOrient.Items.Add($t) }
    $m.MlFmtOrient.SelectedIndex = $(if (([string]$state.IniSaved['Izvoz/EmailPdfStrana']).Trim().ToUpperInvariant() -eq 'USPRAVNO') { 1 } else { 0 })
    $f = ([string]$state.IniSaved['Izvoz/EmailFormat']).Trim().ToUpperInvariant()
    if ($f -eq 'PDF') { $m.MlFmtPdf.IsChecked = $true } elseif ($f -eq 'OBA') { $m.MlFmtBoth.IsChecked = $true } else { $m.MlFmtXlsx.IsChecked = $true }
    $m.MlPrevPdf.IsChecked = $true
    foreach ($rb in @($m.MlFmtPdf, $m.MlFmtXlsx, $m.MlFmtBoth)) { $rb.Add_Checked({ Update-MailFmtState $state.MailDlg }) }
    $m.MlFmtOrient.Add_SelectionChanged({ Update-MailPreview $state.MailDlg })
    foreach ($rb in @($m.MlPrevPdf, $m.MlPrevXls)) { $rb.Add_Checked({ Update-MailPreview $state.MailDlg }) }
    Update-MailFmtState $m
}
function Update-MailFmtState($m) {
    if ($null -eq $m -or -not $m.FmtOn) { return }
    $f = Get-MailFmt $m
    $m.Ext = $(if ($f -eq 'PDF') { 'pdf' } else { 'xlsx' })
    Show-Visible $m.MlFmtOrientPanel ($f -ne 'XLSX')
    Show-Visible $m.MlPrevSwitch ($f -eq 'OBA' -and [bool]$m.OptOn)
    # naziv priloga: nastavak po formatu; oba = isti naziv za .pdf i .xlsx (bez nastavka u polju)
    $t = ($m.MlFile.Text.Trim() -replace '(?i)\.(xlsx|pdf)$', '')
    $m.MlFile.Text = $t + $(if ($f -eq 'PDF') { '.pdf' } elseif ($f -eq 'XLSX') { '.xlsx' } else { '' })
    $m.MlFileLabel.Text = $(if ($f -eq 'PDF') { 'Naziv PDF fajla' } elseif ($f -eq 'XLSX') { 'Naziv Excel fajla' } else { 'Naziv priloga (isti za .pdf i .xlsx)' })
    # sumarna tabela i poseban prilog po vrijednosti su samo u Excelu; analitika je i prva strana PDF-a (3.64.0)
    if ($null -ne $m.MlSum) { $m.MlSum.IsEnabled = ($f -ne 'PDF') }
    if ($null -ne $m.MlAna) { $m.MlAna.Content = $(switch ($f) { 'PDF' { 'Analitika: prva strana PDF-a' } 'OBA' { 'Analitika (PDF i Excel)' } default { 'Analitika: pokazatelji i grafikoni' } }) }
    if ($null -ne $m.ExSplit -and $null -ne $m.SplitKeys -and $m.SplitKeys.Count -gt 1) {
        if ($f -ne 'XLSX' -and $m.ExSplit.SelectedIndex -gt 0) { $m.ExSplit.SelectedIndex = 0 }
        $m.ExSplit.IsEnabled = ($f -eq 'XLSX')
        $m.ExSplit.ToolTip = $(if ($f -eq 'XLSX') { 'Jedan prilog ili poseban Excel prilog za svaku vrijednost izabrane kolone' } else { 'Poseban prilog za svaku vrijednost - samo kad je izabran Excel' })
    }
    $h = ''
    if ($f -eq 'PDF') { $h = 'PDF kao u izvještajima sa servera: zaglavlje tabele na svakoj strani, grupe u bojama, red UKUPNO, slike artikala; Analitika (pokazatelji i grafikoni) je prva strana. Sumarna tabela i poseban prilog po vrijednosti su samo u Excelu; kartice su u PDF-u grupe jedna ispod druge.' }
    elseif ($f -eq 'OBA') { $h = 'U mejlu su dva priloga istog naziva (.pdf i .xlsx). Analitika je prva strana PDF-a i list u Excelu; sumarna tabela je u Excelu; poseban prilog po vrijednosti je samo uz Excel.' }
    $m.MlFmtHint.Text = $h
    Show-Visible $m.MlFmtHint ([bool]$h)
    if ($null -ne $m.MlPreview) { $m.MlPreview.ToolTip = Get-MailPrevTip $m }
    if ($m.OptOn) { Update-MailOptState $m }
}
function Save-MailFmt($m) {
    if ($null -eq $m -or -not $m.FmtOn) { return }
    $u = [ordered]@{}
    $f = Get-MailFmt $m
    $o = $(if (Get-MailPdfLand $m) { 'POLOZENO' } else { 'USPRAVNO' })
    if ([string]$state.IniSaved['Izvoz/EmailFormat'] -cne $f) { $u['Izvoz/EmailFormat'] = $f }
    if ([string]$state.IniSaved['Izvoz/EmailPdfStrana'] -cne $o) { $u['Izvoz/EmailPdfStrana'] = $o }
    if ($u.Count -gt 0 -and (Update-IniFile $IniFile $u)) { foreach ($k in @($u.Keys)) { $state.IniSaved[$k] = $u[$k] } }
}
# PDF i Excel u jedan zip (jedan zahtjev serveru; server 1.23.0+ ga raspakuje u dva priloga); $base = naziv bez nastavka
function New-MailBothZip($m, [string]$zipPath, [string]$base) {
    $dir = Join-Path ([IO.Path]::GetDirectoryName($zipPath)) ([IO.Path]::GetFileNameWithoutExtension($zipPath))
    try {
        [void](New-Item -ItemType Directory -Path $dir -Force)
        $x = Join-Path $dir ($base + '.xlsx')
        New-MailAttachment $m $x
        $p = [IO.Path]::ChangeExtension($x, '.pdf')
        if (-not (Test-Path -LiteralPath $p)) { throw 'PDF prilog nije napravljen.' }
        Write-MailZip $zipPath @($p, $x)
        return 2
    } finally { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
}
# Fajlovi u zip (svaki fajl = poseban prilog kad ga server raspakuje)
function Write-MailZip([string]$zipPath, [string[]]$paths) {
    $fs = [IO.File]::Open($zipPath, [IO.FileMode]::Create, [IO.FileAccess]::ReadWrite, [IO.FileShare]::None)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($p in $paths) {
                $e = $zip.CreateEntry([IO.Path]::GetFileName($p), [System.IO.Compression.CompressionLevel]::Fastest)
                $es = $e.Open()
                try { $b = [IO.File]::ReadAllBytes($p); $es.Write($b, 0, $b.Length) } finally { $es.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}

# Mali pregled Excel tabele (3.32.0) iz pravih podataka tabele: prvi redovi i do 6 kolona, grupe / kartice po izabranoj koloni
# (iz prvih 3.000 redova), red UKUPNO, listovi Sumarno / Analitika. Brend (kad nije kolona tabele), Primarni dobavljac i zaliha
# po objektu se citaju iz baze tek pri pravljenju priloga - u pregledu su primjer (objekti: izabrani).
function Update-MailPreview($m) {
    if ($null -eq $m -or $null -eq $m.MlPrevHost -or $null -eq $m.Data -or $null -eq $m.GroupKeys -or $null -eq $m.ValKeys) { return }
    $d = $m.Data
    $heads = [string[]]$d.Heads; $kinds = [string[]]$m.Kinds
    $n = $heads.Count
    $li = [Math]::Max(0, $m.MlLayout.SelectedIndex)
    $xl = ((Get-MailFmt $m) -ne 'PDF')
    $ana = ($xl -and $m.MlAna.IsChecked -eq $true); $sum = ($xl -and $m.MlSum.IsChecked -eq $true)
    $g = Get-MailGroupKey $m
    $active = ($li -gt 0 -or $ana -or $sum)
    $total = $d.Rows.Count
    $scan = [Math]::Min($total, 3000)
    $cul = $XlsxPrevCulture
    # dodatne kolone kao u prilogu (New-MailGridXlsx): Brend / Primarni dobavljac / Objekat + Zaliha u objektu
    $addH = @(); $pos = $n
    if ($active -and $null -ne $g -and @('brend', 'dob', 'obj') -contains $g.Kind) {
        $pos = Get-MailInsertPos $heads
        $addH = $(switch ($g.Kind) { 'brend' { , @('Brend') } 'dob' { , @('Primarni dobavljač') } default { , @('Objekat', 'Zaliha u objektu') } })
    }
    # primarna klasifikacija reda: dio do prve crtice (P01-01-01 -> P01)
    $klas1 = { param([int]$i) $t = ''; if ($null -ne $d.Klas -and $i -lt @($d.Klas).Count) { $t = ([string]$d.Klas[$i]).Trim() }
               if ($t) { return $t.Split('-')[0].Trim() } else { return '(bez klasifikacije)' } }
    $add = @($addH).Count
    $nh = New-Object System.Collections.ArrayList
    $nk = New-Object System.Collections.ArrayList
    for ($c = 0; $c -le $n; $c++) {
        if ($c -eq $pos) { for ($j = 0; $j -lt $add; $j++) { [void]$nh.Add($addH[$j]); [void]$nk.Add($(if ($j -eq 1) { 'num' } else { 'text' })) } }
        if ($c -lt $n) { [void]$nh.Add($heads[$c]); [void]$nk.Add($kinds[$c]) }
    }
    # kolona grupe u novim kolonama i kolone za prikaz (najvise 6; kolona grupe uvijek)
    $gi = -1
    if ($active -and $null -ne $g) { if ($g.Kind -eq 'col' -or ($g.Kind -eq 'klas1' -and $g.Idx -ge 0)) { $gi = $(if ($g.Idx -ge $pos) { $g.Idx + $add } else { $g.Idx }) } elseif ($add -gt 0) { $gi = $pos } }   # klas1: bez nove kolone
    $show = New-Object System.Collections.ArrayList
    $noPic = ((Get-ExportPicPx $m) -le 0)                                   # Bez slika: kolona Slika se ne prikazuje (3.37.0)
    for ($c = 0; $c -lt $nh.Count -and $show.Count -lt 6; $c++) { if (-not ($noPic -and $nk[$c] -eq 'img')) { [void]$show.Add($c) } }
    if ($gi -ge 0 -and $show.Count -gt 0 -and $show -notcontains $gi) { $show[$show.Count - 1] = $gi }
    $grpOk = ($gi -ge 0 -or ($active -and $null -ne $g -and $g.Kind -eq 'klas1'))
    $fmt = {
        param($v)
        if ($null -eq $v -or $v -is [System.DBNull]) { return '' }
        if ($v -is [string] -and $v.StartsWith($APicMark)) { return '[slika]' }
        if ($v -is [CerAkcPrice]) { return $v.Old.ToString('#,0.##', $cul) + ' → ' + $v.New.ToString('#,0.##', $cul) }      # cijena sa akcijom (3.42.0)
        if ($v -is [datetime]) { return $v.ToString('dd.MM.yyyy') }
        if ($v -is [decimal] -or $v -is [double] -or $v -is [single]) { return ([decimal]$v).ToString('#,0.##', $cul) }
        if ($v -is [int] -or $v -is [long] -or $v -is [int16] -or $v -is [byte]) { return ([long]$v).ToString('#,0', $cul) }
        if ($v -is [bool]) { if ($v) { return 'DA' } else { return 'NE' } }
        return ([string]$v).Trim()
    }
    # red za prikaz: vrijednosti izabranih kolona, dodatne kolone iz $ext
    $mkRow = {
        param($src, $ext)
        $out = New-Object 'string[]' $show.Count
        for ($k = 0; $k -lt $show.Count; $k++) {
            $c = [int]$show[$k]
            if ($c -ge $pos -and $c -lt $pos + $add) { $out[$k] = [string]$ext[$c - $pos] }
            else { $sc = $(if ($c -ge $pos + $add) { $c - $add } else { $c }); $out[$k] = & $fmt $src[$sc] }
        }
        return , $out
    }
    $objs = @()
    if ($null -ne $m.ObjPk) { $objs = Get-ORepObjPicked $m.ObjPk }
    $objNames = @{}
    if ($null -ne $state.RepObjList) { foreach ($row in $state.RepObjList.Rows) { $objNames[([string]$row['Sifra']).Trim()] = ([string]$row['Naziv']).Trim() } }
    $objText = { param([string]$c) if ($objNames[$c]) { return "$c - $($objNames[$c])" } else { return $c } }
    $samples = @{ 'brend' = @('Brend A', 'Brend B', 'Brend C'); 'dob' = @('1203 - Dobavljač A', '1544 - Dobavljač B', '2010 - Dobavljač C') }
    $note = "Pregled: prvi redovi i $($show.Count) od $($nh.Count) kolona; prilog ima sve redove ($total) i kolone."
    $spec = @{ Heads = [string[]]@($show | ForEach-Object { $nh[$_] }); Sheet = $(if ($m.Sheet) { [string]$m.Sheet } else { 'Podaci' }); Mode = 'PLAIN' }
    $spec.W = [double[]]@($show | ForEach-Object { if ($nk[$_] -eq 'num') { 0.9 } elseif ($nk[$_] -eq 'img') { 0.7 } elseif ($_ -eq 1) { 1.8 } else { 1.2 } })
    $spec.Extra = @($(if ($sum) { 'Sumarno' }), $(if ($ana) { 'Analitika' }))
    if ($li -gt 0 -and $grpOk) {
        # grupe iz prvih redova: kljuc grupe za svaki red
        $by = @{}; $cnt = @{}
        for ($i = 0; $i -lt $scan; $i++) {
            $src = $d.Rows[$i]
            $keys = $(switch ($g.Kind) {
                'col' { $v = $src[$g.Idx]; if ($null -eq $v -or $v -is [System.DBNull]) { , @('(prazno)') } elseif ($v -is [datetime]) { , @($v.ToString('dd.MM.yyyy')) } else { $t = ([string]$v).Trim(); , @($(if ($t) { $t } else { '(prazno)' })) } }
                'brend' { if ($null -ne $d.Brands) { $t = ([string]$d.Brands[$i]).Trim(); , @($(if ($t) { $t } else { '(bez brenda)' })) } else { , @($samples['brend'][$i % 3]) } }
                'dob' { , @($samples['dob'][$i % 3]) }
                'klas1' { , @(& $klas1 $i) }
                default { , @($objs | Select-Object -First 3 | ForEach-Object { & $objText $_ }) }
            })
            foreach ($k in $keys) {
                if (-not $by.ContainsKey($k)) { $by[$k] = New-Object System.Collections.ArrayList; $cnt[$k] = 0 }
                $cnt[$k]++
                if ($by[$k].Count -lt 3) {
                    $ext = $(if ($g.Kind -eq 'obj') { , @($k, '…') } elseif ($add -gt 0) { , @($k) } else { , @() })
                    [void]$by[$k].Add((& $mkRow $src $ext))
                }
            }
        }
        $order = @($by.Keys | Sort-Object @{ Expression = { ([string]$_).StartsWith('(') } }, @{ Expression = { [string]$_ } })
        $lbl = $(if ($g.Kind -eq 'klas1') { 'Primarna klasifikacija' } else { $nh[$gi] })
        $spec.Mode = $(if ($li -eq 2) { 'KARTICE' } else { 'GRUPE' })
        $spec.Groups = @($order | Select-Object -First $(if ($li -eq 2) { 4 } else { 2 }) | ForEach-Object {
            @{ Name = [string]$_; Title = "$($lbl): $_  ·  $(Format-GenRows $cnt[$_])$(if ($scan -lt $total) { '+' })"; Rows = $by[$_]; Sub = $null } })
        $spec.More = ($order.Count -gt 2)
        if ($g.Kind -eq 'obj' -and $objs.Count -eq 0) { $note = 'Izaberi bar jedan objekat.' }
        elseif ($g.Kind -eq 'brend' -and $null -eq $d.Brands -or $g.Kind -eq 'dob') { $note += " Grupe ($lbl) su primjer - prave vrijednosti se čitaju iz šifarnika pri pravljenju priloga." }
        elseif ($g.Kind -eq 'obj') { $note += ' Zaliha u objektu se čita pri pravljenju priloga; artikal je u grupi objekta samo ako tamo ima zalihu.' }
        elseif ($scan -lt $total) { $note += " Grupe u pregledu su iz prvih $scan redova." }
    } else {
        $ext = @()
        if ($add -gt 0) { $ext = $(switch ($g.Kind) { 'brend' { , @('…') } 'dob' { , @('…') } default { , @($(if ($objs.Count) { & $objText $objs[0] } else { '…' }), '…') } }) }
        $spec.Rows = @(for ($i = 0; $i -lt [Math]::Min($total, 5); $i++) { , (& $mkRow $d.Rows[$i] $ext) })
        $spec.More = ($total -gt 5)
        if (($m.MlTot.IsChecked -eq $true) -and $li -eq 0) {
            # red UKUPNO: zbir brojcanih kolona (jednom po tabeli)
            if ($null -eq $m.PrevSums) {
                $m.PrevSums = @{}
                for ($c = 0; $c -lt $n; $c++) {
                    if ($kinds[$c] -ne 'num') { continue }
                    $sv = [decimal]0; foreach ($rw in $d.Rows) { $v = $rw[$c]; if ($null -ne $v -and $v -isnot [System.DBNull]) { try { $sv += [decimal]$v } catch { } } }
                    $m.PrevSums[$c] = $sv
                }
            }
            $spec.Total = [string[]]@($show | ForEach-Object {
                $c = [int]$_; $sc = $(if ($c -ge $pos + $add) { $c - $add } elseif ($c -ge $pos) { -1 } else { $c })
                if ($c -eq 0) { 'UKUPNO' } elseif ($sc -ge 0 -and $m.PrevSums.ContainsKey($sc)) { ([decimal]$m.PrevSums[$sc]).ToString('#,0.##', $cul) } else { '' } })
        }
    }
    $spec.Note = $note
    if (Test-MailPrevPdf $m) {
        if ($null -ne $m.MlPrevLabel) { $m.MlPrevLabel.Text = 'Pregled PDF-a' }
        Show-ORepPdfPreview $m.MlPrevHost $spec $MailPdfAccent (Get-MailPdfLand $m) ([string]$m.Title)
    } else {
        if ($null -ne $m.MlPrevLabel) { $m.MlPrevLabel.Text = 'Pregled tabele' }
        Show-OXlsxPreview $m.MlPrevHost $spec
    }
}

# ---------- Excel prilog tabele u pozadini (3.30.0): prozor ostaje ziv dok se pravi i veliki prilog ----------
# Funkcije za Excel (gore) se prenose u pozadinski runspace kao tekst (jednom po pokretanju), uz palete i stilove.
$XlsxBgFns = @('Get-XlsxColName', 'ConvertTo-XmlText', 'Get-XlsxSheetName', 'Write-Xlsx', 'Get-XlsxExtraXfs', 'Test-XlsxNum', 'New-XlsxCell', 'Get-XlsxShownLen', 'New-XlsxBlocksXml',
               'Get-XlsxChartTx', 'New-XlsxChartXml', 'New-XlsxAnalytics', 'Test-GenNum', 'Get-GenKey', 'Format-GenLabel', 'Get-GenColKinds', 'Format-GenRows',
               'Get-GenAgg', 'Get-GenGroups', 'Get-GenSummaryBlocks', 'Get-GenTopShare', 'New-GenAnalytics', 'New-GenTotalRow', 'Get-GenXlsxParts',
               'Get-MailInsertPos', 'New-MailGridXlsx', 'Get-XlsxPicBytes',
               'ConvertTo-PdfCellText', 'ConvertTo-PdfData', 'Write-CerPdf', 'ConvertTo-CerJpeg', 'Get-PdfPicMap', 'Write-MailTable', 'ConvertTo-PdfAna',
               'Add-CerType', 'Set-XlsxTblLook', 'Get-TblLook', 'Get-TblMix', 'Set-XlsxLetterhead', 'Get-TblGroupPal')   # 3.68.0: CerPdf iz kesa i u pozadini; 3.72.0 izgled tabele; 3.74.0 zaglavlje firme; 4.3.0 boje grupa
function Get-XlsxBgDefs {
    if ($state.XlsxBgDefs) { return $state.XlsxBgDefs }
    $sb = New-Object System.Text.StringBuilder
    foreach ($n in $XlsxBgFns) {
        $f = Get-Command $n -CommandType Function -ErrorAction Stop
        $a = $f.ScriptBlock.Ast
        if ($a -is [System.Management.Automation.Language.FunctionDefinitionAst]) { [void]$sb.AppendLine($a.Extent.Text) }
        else { [void]$sb.AppendLine("function $n {"); [void]$sb.AppendLine($f.ScriptBlock.ToString()); [void]$sb.AppendLine('}') }
    }
    $state.XlsxBgDefs = $sb.ToString()
    return $state.XlsxBgDefs
}
function Get-XlsxBgVars { return @{ XlsxPalette = $XlsxPalette; XS = $XS; ChartColors = $ChartColors; CerPdfCs = $CerPdfCs; CerTypeDir = $CerTypeDir; CerTypeStats = $CerTypeStats
                                     TblLook = $TblLook; TblThemes = $TblThemes; TblHeads = $TblHeads; TblGrids = $TblGrids; TblDens = $TblDens; FirmHead = $FirmHead } }
$MailBgWorker = {
    param([string]$defs, $vars, $a)
    $ErrorActionPreference = 'Stop'
    try {
        foreach ($k in @($vars.Keys)) { Set-Variable -Name $k -Value $vars[$k] }
        . ([scriptblock]::Create($defs))
        New-MailGridXlsx $a.Path $a.Sheet $a.Title $a.Sub $a.Heads $a.Rows $a.Kinds $a.O $a.Idents $a.Extra $a.Pics $a.Pdf
        return @{ Ok = $true; Error = '' }
    } catch { return @{ Ok = $false; Error = $_.Exception.Message } }
}
# Skripta u pozadini (bazen $OPool): prozor se osvjezava, indikator posle 250 ms; -Cancelable: dugme Prekini.
# Vraca izlaz skripte; prekid baca gresku 'Prekinuto.'
function Invoke-CerBackground($win, [scriptblock]$script, [object[]]$argList, [string]$text = 'Pripremam...', [switch]$Cancelable) {
    $ps = [PowerShell]::Create()
    $ps.RunspacePool = $OPool
    [void]$ps.AddScript($script.ToString(), $true)
    foreach ($x in $argList) { [void]$ps.AddArgument($x) }
    $state.PicStop = $false
    $sw = [System.Diagnostics.Stopwatch]::StartNew()
    $shown = $false
    try {
        $h = $ps.BeginInvoke()
        while (-not $h.IsCompleted) {
            if ($Cancelable -and $state.PicStop) { $ps.Stop(); throw 'Prekinuto.' }
            if (-not $shown -and $sw.ElapsedMilliseconds -gt 250) {
                if ($Cancelable) { Show-OLoader $win $true $text -Cancelable } else { Show-OLoader $win $true $text }
                $shown = $true
            }
            if ($shown -and $sw.ElapsedMilliseconds -gt 3000) { $tb = $win.FindName('LoaderText'); if ($null -ne $tb) { $tb.Text = "$text  ($([int]$sw.Elapsed.TotalSeconds) s)" } }
            Flush-UI $win
            Start-Sleep -Milliseconds 15
        }
        return , $ps.EndInvoke($h)
    }
    finally {
        if ($shown) { Show-OLoader $win $false }
        $ps.Dispose()
    }
}
# Gdje idu dodatne kolone (Brend / Objekat): iza Naziva, inace iza Identa, inace na kraj
function Get-MailInsertPos([string[]]$heads) {
    for ($i = 0; $i -lt $heads.Count; $i++) { if ($heads[$i] -match '^(?i)\s*naziv') { return $i + 1 } }
    for ($i = 0; $i -lt $heads.Count; $i++) { if ($heads[$i] -match '^(?i)\s*(ident|šifra|sifra)') { return $i + 1 } }
    return $heads.Count
}
# Prilog tabele (radi i u pozadini): obicna tabela ili izabrani izgled. Primarna klasifikacija (3.35.2) grupise po krovnom nivou
# kolone Klasifikacija bez nove kolone u tabeli. Kolona Brend, Primarni dobavljac ili Objekti dodaje kolone:
# Brend (iz $extra.PerRow - kolona tabele, ili $extra.Table: acIdent, Brend), Primarni dobavljac ($extra.Table: acIdent, Dobavljac;
# 3.32.0), Objekat + Zaliha u objektu ($extra.Table: acIdent, Objekat, Zaliha) - red artikla se ponavlja za svaki objekat sa zalihom.
# $pdf (3.63.0, opciono): @{ Format = PDF / OBA; Title; Sub; Firm; Right; Footer; Landscape; Accent } - PDF umjesto Excela (PDF: $path je
# .pdf) ili uz Excel (OBA: isti naziv sa .pdf); bez $pdf Excel kao do sad.
function New-MailGridXlsx([string]$path, [string]$sheet, [string]$title, [string]$sub, [string[]]$heads, $rows, [string[]]$kinds, $o, $idents, $extra, $pics = $null, $pdf = $null) {
    if ($null -eq $o) { Write-MailTable $path $sheet $heads $rows $null $null $pics $pdf; return }
    $gi = 0; $vi = -1
    if ($o.V.Kind -eq 'col') { $vi = [int]$o.V.Idx }
    if ($o.G.Kind -eq 'col') { $gi = [int]$o.G.Idx }
    elseif ($o.G.Kind -eq 'klas1') {
        # primarna klasifikacija (3.35.2): kljuc grupe iz kolone Klasifikacija (P01-01-01 -> P01) u pomocnoj koloni na kraju, koja
        # sluzi samo za grupe / kartice / analitiku / sumarnu tabelu - u Excel tabeli su samo kolone izabrane u tabeli (kao u izvjestajima)
        $n = $heads.Count; $ki = [int]$o.G.Idx
        $hx = New-Object 'string[]' ($n + 1); [Array]::Copy($heads, $hx, $n); $hx[$n] = 'Primarna klasifikacija'
        $kx = New-Object 'string[]' ($n + 1); [Array]::Copy($kinds, $kx, $n); $kx[$n] = 'text'
        $rx = New-Object System.Collections.ArrayList($rows.Count)
        for ($i = 0; $i -lt $rows.Count; $i++) {
            $src = $rows[$i]
            $dst = New-Object object[] ($n + 1); [Array]::Copy($src, $dst, $n)
            $b = ''
            if ($null -ne $extra -and $null -ne $extra.PerRow -and $i -lt @($extra.PerRow).Count) { $b = ([string]$extra.PerRow[$i]).Trim() }
            elseif ($ki -ge 0) { $kv = $src[$ki]; if ($null -ne $kv -and $kv -isnot [System.DBNull]) { $b = ([string]$kv).Trim() } }
            if ($b) { $b = $b.Split('-')[0].Trim() }
            $dst[$n] = $(if ($b) { $b } else { '(bez klasifikacije)' })
            [void]$rx.Add($dst)
        }
        $po = @{ Layout = $o.Layout; Gi = $n; Vi = $vi; Analitika = $o.Analitika; Sumarno = $o.Sumarno; Ukupno = $o.Ukupno; Kinds = $kx }
        $parts = Get-GenXlsxParts $title $sub $hx $rx $po
        $cut = { param($a) $b2 = New-Object object[] $n; [Array]::Copy($a, $b2, $n); return , $b2 }
        if ($null -ne $parts.Layout) {
            foreach ($grp in $parts.Layout.Groups) { $nr = New-Object System.Collections.ArrayList; foreach ($v in $grp.Rows) { [void]$nr.Add((& $cut $v)) }; $grp.Rows = $nr }
        }
        $out = New-Object System.Collections.ArrayList
        foreach ($v in $parts.Rows) { [void]$out.Add((& $cut $v)) }
        Write-MailTable $path $sheet $heads $out $parts.Layout $parts.Extra $pics $pdf
        return
    }
    elseif ($o.G.Kind -eq 'brend' -or $o.G.Kind -eq 'dob' -or $o.G.Kind -eq 'obj') {
        $add = 1; if ($o.G.Kind -eq 'obj') { $add = 2 }
        $n = $heads.Count
        $pos = Get-MailInsertPos $heads
        $nh = New-Object 'string[]' ($n + $add); $nk = New-Object 'string[]' ($n + $add)
        [Array]::Copy($heads, 0, $nh, 0, $pos); [Array]::Copy($heads, $pos, $nh, $pos + $add, $n - $pos)
        [Array]::Copy($kinds, 0, $nk, 0, $pos); [Array]::Copy($kinds, $pos, $nk, $pos + $add, $n - $pos)
        $none1 = '(bez brenda)'
        if ($o.G.Kind -eq 'dob') { $nh[$pos] = 'Primarni dobavljač'; $nk[$pos] = 'text'; $none1 = '(bez dobavljača)' }
        elseif ($add -eq 1) { $nh[$pos] = 'Brend'; $nk[$pos] = 'text' }
        else { $nh[$pos] = 'Objekat'; $nk[$pos] = 'text'; $nh[$pos + 1] = 'Zaliha u objektu'; $nk[$pos + 1] = 'num' }
        $map = @{}
        if ($null -ne $extra -and $null -ne $extra.Table) {
            foreach ($r in $extra.Table.Rows) {
                $id = ([string]$r[0]).Trim()
                if ($add -eq 1) { $map[$id] = ([string]$r[1]).Trim(); continue }
                if (-not $map.ContainsKey($id)) { $map[$id] = New-Object System.Collections.ArrayList }
                [void]$map[$id].Add(@(([string]$r[1]).Trim(), [decimal]$r[2]))
            }
        }
        $none = @(, @('(bez zalihe u objektima)', [decimal]0))
        $nrows = New-Object System.Collections.ArrayList($rows.Count)
        for ($i = 0; $i -lt $rows.Count; $i++) {
            $src = $rows[$i]
            $id = ''; if ($null -ne $idents -and $i -lt $idents.Count) { $id = [string]$idents[$i] }
            if ($add -eq 1) {
                $dst = New-Object object[] ($n + 1)
                [Array]::Copy($src, 0, $dst, 0, $pos); [Array]::Copy($src, $pos, $dst, $pos + 1, $n - $pos)
                $b = ''
                if ($null -ne $extra -and $null -ne $extra.PerRow) { $b = [string]$extra.PerRow[$i] }
                elseif ($id -and $map.ContainsKey($id)) { $b = [string]$map[$id] }
                if (-not $b.Trim()) { $b = $none1 }                               # na kraju spiska grupa
                $dst[$pos] = $b
                [void]$nrows.Add($dst)
                continue
            }
            $lst = $none
            if ($id -and $map.ContainsKey($id)) { $lst = $map[$id] }
            foreach ($e in $lst) {
                $dst = New-Object object[] ($n + 2)
                [Array]::Copy($src, 0, $dst, 0, $pos); [Array]::Copy($src, $pos, $dst, $pos + 2, $n - $pos)
                $dst[$pos] = $e[0]; $dst[$pos + 1] = $e[1]
                [void]$nrows.Add($dst)
            }
        }
        $heads = $nh; $kinds = $nk; $rows = $nrows
        $gi = $pos
        if ($vi -ge $pos) { $vi += $add }
        if ($o.V.Kind -eq 'objzal' -and $add -eq 2) { $vi = $pos + 1 }
    }
    $po = @{ Layout = $o.Layout; Gi = $gi; Vi = $vi; Analitika = $o.Analitika; Sumarno = $o.Sumarno; Ukupno = $o.Ukupno; Kinds = $kinds }
    $parts = Get-GenXlsxParts $title $sub $heads $rows $po
    Write-MailTable $path $sheet $heads $parts.Rows $parts.Layout $parts.Extra $pics $pdf
}
# ---------- PDF prilog tabele (3.63.0) ----------
# Isti PDF kao izvjestaji sa servera (Posalji-Izvjestaje.ps1 1.28.0+): C# klasa CerPdf iz resursi\CerPdf.cs (isti fajl je u skripti),
# bez stampaca i bez Worda; tabela sa zaglavljem na svakoj strani, grupe kao trake u boji, red UKUPNO podebljan, slike artikala.
$CerPdfCs = Get-CerText 'resursi\CerPdf.cs'
# Vrijednost celije za PDF (tekst); $dec = broj decimala kolone
function ConvertTo-PdfCellText($v, [int]$dec) {
    if ($null -eq $v -or $v -is [DBNull]) { return '' }
    $cul = [Globalization.CultureInfo]::GetCultureInfo('de-DE')                # 1.234,56 kao u izvjestajima
    if ($v -is [CerAkcPrice]) { return $v.New.ToString('N' + $dec, $cul) }
    if ($v -is [datetime]) { if ($v.TimeOfDay.TotalSeconds -gt 0) { return $v.ToString('dd.MM.yyyy HH:mm') } return $v.ToString('dd.MM.yyyy') }
    if ($v -is [bool]) { if ($v) { return 'DA' } return 'NE' }
    if ($v -is [byte] -or $v -is [int16] -or $v -is [int] -or $v -is [long]) { return ([long]$v).ToString('N0', $cul) }
    if ($v -is [decimal] -or $v -is [double] -or $v -is [single]) { return ([decimal]$v).ToString('N' + $dec, $cul) }
    return ([string]$v).Trim()
}
# Tabela (zaglavlja, redovi, layout sa grupama; slike kao oznake u celijama) -> kolone i redovi za Write-CerPdf. Kartice (svaka
# grupa na svom listu Excela) su u PDF-u grupe jedna ispod druge. Isti kod je u Posalji-Izvjestaje.ps1.
function ConvertTo-PdfData([string[]]$heads, $rows, $layout, [string]$accent) {
    $picMark = [string][char]1 + 'IMG:'
    $n = $heads.Count
    $src = New-Object System.Collections.ArrayList                          # @{ Band; Color } ili @{ Vals }
    if ($null -ne $layout -and @($layout.Groups).Count -gt 0) {
        $gi = 0
        foreach ($g in $layout.Groups) {
            $bc = $(if ($null -ne $TblLook -and $TblLook.Grupe) { [string]$TblLook.Base } else { '#' + ([string]$ChartColors[$gi % $ChartColors.Count]).TrimStart('#') })      # 4.3.0 / 1.40.0
            [void]$src.Add(@{ Band = $(if ($g.Title) { [string]$g.Title } else { [string]$g.Key }); Color = $bc })
            foreach ($x in $g.Rows) { [void]$src.Add(@{ Vals = $x }) }
            $gi++
        }
    } else { foreach ($x in $rows) { [void]$src.Add(@{ Vals = $x }) } }
    # vrsta kolone: broj (desno, decimale), slika, tekst (dug tekst se lomi)
    $num = New-Object 'int[]' $n; $txt = New-Object 'int[]' $n; $pic = New-Object 'bool[]' $n; $dec = New-Object 'int[]' $n; $len = New-Object 'int[]' $n; $isDec = New-Object 'bool[]' $n
    $cnt = 0
    foreach ($e in $src) {
        if ($null -ne $e.Band) { continue }
        $vals = @($e.Vals)
        for ($c = 0; $c -lt [Math]::Min($n, $vals.Count); $c++) {
            $v = $vals[$c]
            if ($null -eq $v -or $v -is [DBNull]) { continue }
            if ($v -is [string]) {
                if ($v.StartsWith($picMark)) { $pic[$c] = $true; continue }
                if ($v.Trim()) { $txt[$c]++; $len[$c] = [Math]::Max($len[$c], $v.Trim().Length) }
                continue
            }
            if ($v -is [CerAkcPrice] -or $v -is [decimal] -or $v -is [double] -or $v -is [single]) {
                $num[$c]++; $isDec[$c] = $true
                $d = [decimal]$v; $k = 0
                while ($k -lt 4 -and $d -ne [Math]::Truncate($d)) { $d *= 10; $k++ }
                $dec[$c] = [Math]::Max($dec[$c], $k)
            } elseif ($v -is [byte] -or $v -is [int16] -or $v -is [int] -or $v -is [long]) { $num[$c]++ }
            else { $txt[$c]++; $len[$c] = [Math]::Max($len[$c], ([string]$v).Length) }
        }
        if (++$cnt -gt 3000) { break }
    }
    $cols = @(for ($c = 0; $c -lt $n; $c++) {
        $h = [string]$heads[$c]
        $qty = ($h -match '(?i)koli[cč]in|zalih|kol\.')
        if ($isDec[$c]) { $dec[$c] = $(if ($qty) { [Math]::Min(3, $dec[$c]) } else { [Math]::Max(2, [Math]::Min(4, $dec[$c])) }) }
        $isNum = ($num[$c] -gt 0 -and $num[$c] -ge $txt[$c])
        @{ Head = $h; Pic = $pic[$c]; Wrap = (-not $isNum -and -not $pic[$c] -and $len[$c] -gt 22); Align = $(if ($pic[$c]) { 'C' } elseif ($isNum) { 'R' } else { 'L' }) }
    })
    $out = New-Object System.Collections.ArrayList
    foreach ($e in $src) {
        if ($null -ne $e.Band) { [void]$out.Add(@{ Band = $e.Band; Color = $e.Color }); continue }
        $vals = @($e.Vals)
        $cells = New-Object 'string[]' $n
        $empty = $true; $sumRow = $false; $akc = $null
        for ($c = 0; $c -lt $n; $c++) {
            $v = $(if ($c -lt $vals.Count) { $vals[$c] } else { $null })
            if ($v -is [string] -and $v.StartsWith($picMark)) { $cells[$c] = $v.Substring($picMark.Length); continue }
            $cells[$c] = ConvertTo-PdfCellText $v $dec[$c]
            if ($cells[$c]) { $empty = $false }
            if ($v -is [string] -and $v.Trim() -match '^(UKUPNO|Ukupno)\b') { $sumRow = $true }
            if ($v -is [CerAkcPrice]) { if ($null -eq $akc) { $akc = New-Object 'string[]' $n }; $akc[$c] = '#C62828' }
        }
        if ($empty) { continue }                                              # prazan red (razmak izmedju grupa u Excelu)
        $row = @{ Cells = $cells }
        if ($sumRow) { $row.Bold = New-Object 'bool[]' $n; for ($c = 0; $c -lt $n; $c++) { $row.Bold[$c] = $true } }
        if ($null -ne $akc) { $row.Colors = $akc }
        [void]$out.Add($row)
    }
    return @{ Cols = $cols; Rows = $out }
}
# Kolone, redovi i opcije -> [CerPdf]::Write; vraca broj strana. Isti kod je u Posalji-Izvjestaje.ps1.
# Analitika (@{ Title; Subtitle; Kpis; Charts }) -> CerPdfAna za prvu stranu PDF-a (1.31.0 / Cer IT 3.64.0). Brojevi kao u tabeli
# (1.234,56); udio (pie / doughnut) u %, bar najveci prvi. Isti kod je u Posalji-Izvjestaje.ps1 i u Cer IT-u.
# 1.32.0 / Cer IT 3.66.0: $look (Get-AnaLook u skripti) = tema, stil, zaobljenje, natpis CEROVO, boje grafikona; kartica Zarada
# (Profit) svojom paletom. Bez $look izgled je kao 1.31.0.
function ConvertTo-PdfPal($p) {
    if ($null -eq $p) { return $null }
    return [string[]]@($p.Base, $p.Deep, $p.OnLbl, $p.OnSub, $p.OnBadge, $p.Light, $p.Dark, $p.Line, $p.Mark, $p.MarkOff, $p.Text, $p.Border, $p.Mid)
}
function ConvertTo-PdfAna($ana, $look = $null) {
    if ($null -eq $ana) { return $null }
    $cul = [Globalization.CultureInfo]::GetCultureInfo('de-DE')
    $a = New-Object CerPdfAna
    $a.Title = [string]$ana.Title; $a.Sub = [string]$ana.Subtitle
    $kl = New-Object 'System.Collections.Generic.List[CerPdfKpi]'
    foreach ($k in @($ana.Kpis)) {
        if ($null -eq $k) { continue }
        if ($k.Profit -and $null -ne $look -and -not $look.Zarada) { continue }
        $x = New-Object CerPdfKpi
        $x.Label = [string]$k.Label
        $x.Value = $(if ($k.Int) { ([decimal]$k.Value).ToString('N0', $cul) } else { ([decimal]$k.Value).ToString('N2', $cul) })
        if ($null -ne $k.SubPct -and $k.SubText) { $x.Badge = ([decimal]$k.SubPct).ToString('0.0', $cul) + ' %'; $x.Sub = [string]$k.SubText }
        if ($k.Profit -and $null -ne $look) { $x.Pal = ConvertTo-PdfPal $(if ([decimal]$k.Value -lt 0) { $look.Loss } else { $look.P }) }
        $kl.Add($x)
    }
    $a.Kpis = $kl.ToArray()
    $cl = New-Object 'System.Collections.Generic.List[CerPdfChart]'
    foreach ($ch in @($ana.Charts)) {
        if ($null -eq $ch) { continue }
        if ($ch.Profit -and $null -ne $look -and -not $look.Zarada) { continue }
        $vals = [double[]]@(@($ch.Vals) | ForEach-Object { [double]$_ })
        $cats = [string[]]@(@($ch.Cats) | ForEach-Object { [string]$_ })
        if ($vals.Count -eq 0) { continue }
        if ([string]$ch.Type -eq 'bar') { [array]::Reverse($vals); [array]::Reverse($cats) }       # u Excelu obrnutim redom, ovdje najveci prvi
        $pct = (@('pie', 'doughnut') -contains [string]$ch.Type)
        $sum = [double]0; $int = $true
        foreach ($v in $vals) { $sum += [Math]::Max(0, $v); if ($v -ne [Math]::Truncate($v)) { $int = $false } }
        $lb = New-Object 'string[]' $vals.Count
        for ($i = 0; $i -lt $vals.Count; $i++) {
            $lb[$i] = $(if ($pct) { $(if ($sum -gt 0) { ([Math]::Round($vals[$i] / $sum * 100, 1)).ToString('0.0', $cul) + ' %' } else { '' }) }
                        elseif ($int) { ([decimal]$vals[$i]).ToString('N0', $cul) } else { ([decimal]$vals[$i]).ToString('N2', $cul) })
        }
        $x = New-Object CerPdfChart
        $x.Type = [string]$ch.Type; $x.Title = [string]$ch.Title; $x.Cats = $cats; $x.Vals = $vals; $x.Labels = $lb; $x.Profit = [bool]$ch.Profit
        $cl.Add($x)
    }
    $a.Charts = $cl.ToArray()
    $a.Colors = [string[]]@($ChartColors | ForEach-Object { '#' + ([string]$_).TrimStart('#') })
    if ($null -ne $look) {
        $a.Pal = ConvertTo-PdfPal $look.T; $a.Style = [string]$look.Stil; $a.Radius = [double]$look.Ugao; $a.NoMark = -not $look.Logo
        $a.ProfitBar = [string]$look.P.Mid
        if ($look.Explicit) { $a.Bar = [string]$look.T.Solid; $a.Colors = [string[]]@($look.T.Chart | ForEach-Object { '#' + ([string]$_).TrimStart('#') }) }
        if ($null -ne $look.Sek) { $a.MarkPath = [string]$look.Sek.Path; $a.MarkColor = [string]$look.MarkCol; $a.MarkName = [string]$look.Sek.Name; $a.MarkStyle = [string]$look.Ikona }   # 1.33.0
    }
    return $a
}
function Write-CerPdf([string]$path, $cols, $rows, $o) {
    $cl = New-Object 'System.Collections.Generic.List[CerPdfCol]'
    foreach ($c in @($cols)) {
        $x = New-Object CerPdfCol
        $x.Head = [string]$c.Head; $x.Align = [string]$c.Align; $x.Pic = [bool]$c.Pic; $x.Wrap = [bool]$c.Wrap
        $cl.Add($x)
    }
    $rl = New-Object 'System.Collections.Generic.List[CerPdfRow]'
    foreach ($r in $rows) {
        $x = New-Object CerPdfRow
        if ($null -ne $r.Band) { $x.Band = [string]$r.Band; $x.Color = [string]$r.Color }
        else {
            $x.Cells = [string[]]@($r.Cells)
            if ($r.Bold) { $x.Bold = [bool[]]@($r.Bold) }
            if ($r.Colors) { $x.Colors = [string[]]@($r.Colors) }
        }
        $rl.Add($x)
    }
    $po = New-Object CerPdfOpt
    $po.Title = [string]$o.Title; $po.Sub = [string]$o.Sub; $po.Firm = [string]$o.Firm; $po.Right = [string]$o.Right; $po.Footer = [string]$o.Footer
    $po.Accent = [string]$o.Accent; $po.Created = [string]$o.Created; $po.Landscape = [bool]$o.Landscape
    $tl = $(if ($null -ne $o.Tbl) { $o.Tbl } else { $TblLook })                       # 3.72.0 / 1.37.0: izgled tabele
    if ($null -ne $tl) {
        $po.Accent = [string]$tl.Base; $po.HeadBg = [string]$tl.HeadBg; $po.HeadFg = [string]$tl.HeadFg; $po.HeadLine = [string]$tl.HeadLine; $po.HeadLineW = [double]$tl.HeadLineW
        $po.ZebraBg = $(if ($tl.Zebra) { [string]$tl.ZebraBg } else { '' }); $po.GridColor = [string]$tl.Grid
        $po.Grid = $(if ($tl.Linije -eq 'MREZA') { 2 } elseif ($tl.Linije -eq 'REDOVI') { 1 } else { 0 })
        $po.HeadBox = [bool]$tl.HeadBox                                                  # 3.74.0 / 1.38.0: okvir zaglavlja, gustina
        if ($tl.PdfFont -gt 0) { $po.Font = [double]$tl.PdfFont; $po.Pad = [double]$tl.PdfPad }
    }
    $fh = $(if ($null -ne $o.FirmHead) { $o.FirmHead } else { $FirmHead })            # 3.74.0 / 1.38.0: zaglavlje firme
    if ($null -ne $fh -and [int]$fh.Mode -gt 0) {
        $po.FirmHead = [int]$fh.Mode; $po.FirmTextA = [string]$fh.TextA; $po.FirmTextB = [string]$fh.TextB
        if ($null -ne $fh.Jpg -and $fh.Jpg.Bytes -is [byte[]]) { $po.FirmLogo = $fh.Jpg.Bytes }
    }
    if ($null -ne $o.Ana) { $po.Ana = ConvertTo-PdfAna $o.Ana }                       # 1.31.0: strana Analitika
    if ($o.Font) { $po.Font = [double]$o.Font }
    if ($o.PicPt) { $po.PicPt = [double]$o.PicPt }
    if ($null -ne $o.Pics) {
        $keys = @($o.Pics.Keys)
        $po.PicKeys = [string[]]$keys
        $po.PicBytes = New-Object 'byte[][]' $keys.Count
        for ($i = 0; $i -lt $keys.Count; $i++) {                               # bez $( ) - niz bajtova se ne razvija u PowerShell objekte
            $pb = $o.Pics[$keys[$i]]
            if ($pb -is [byte[]]) { $po.PicBytes[$i] = $pb } elseif ($null -ne $pb -and $pb.Bytes -is [byte[]]) { $po.PicBytes[$i] = $pb.Bytes }
        }
    }
    return [CerPdf]::Write($path, $cl, $rl, $po)
}
# Slika u JPEG (PDF prima samo JPEG): bajtovi koji vec jesu JPEG se vracaju kakvi jesu; $null ako slika ne valja
function ConvertTo-CerJpeg([byte[]]$b) {
    if ($null -eq $b -or $b.Length -lt 4) { return $null }
    if ($b[0] -eq 0xFF -and $b[1] -eq 0xD8) { return , $b }
    Add-Type -AssemblyName System.Drawing
    try {
        $ms = New-Object System.IO.MemoryStream(, $b)
        try {
            $src = [System.Drawing.Image]::FromStream($ms, $false, $false)
            try {
                $bmp = New-Object System.Drawing.Bitmap($src.Width, $src.Height)
                try {
                    $g = [System.Drawing.Graphics]::FromImage($bmp)
                    try { $g.Clear([System.Drawing.Color]::White); $g.DrawImage($src, 0, 0, $src.Width, $src.Height) } finally { $g.Dispose() }
                    $codec = @([System.Drawing.Imaging.ImageCodecInfo]::GetImageEncoders() | Where-Object { $_.MimeType -eq 'image/jpeg' })[0]
                    $ep = New-Object System.Drawing.Imaging.EncoderParameters(1)
                    $ep.Param[0] = New-Object System.Drawing.Imaging.EncoderParameter([System.Drawing.Imaging.Encoder]::Quality, [long]85)
                    $out = New-Object System.IO.MemoryStream
                    try { $bmp.Save($out, $codec, $ep); return , $out.ToArray() } finally { $out.Dispose() }
                } finally { $bmp.Dispose() }
            } finally { $src.Dispose() }
        } finally { $ms.Dispose() }
    } catch { return $null }
}
# Slike artikala za PDF: kljuc -> JPEG (iz kesa, smanjeno na 2x velicinu u celiji, najvise 600 px)
function Get-PdfPicMap($pics) {
    if ($null -eq $pics -or $null -eq $pics.Files -or [int]$pics.Px -le 0) { return $null }
    $max = [Math]::Min(600, [int]$pics.Px * 2)
    $map = @{}
    foreach ($k in @($pics.Files.Keys)) {
        $f = [string]$pics.Files[$k]
        if (-not $f) { continue }
        try {
            $r = Get-XlsxPicBytes $f $max
            if ($null -eq $r) { continue }
            $j = ConvertTo-CerJpeg ([byte[]]$r.Bytes)
            if ($null -ne $j) { $map[[string]$k] = $j }
        } catch { }                                                          # slika koja ne valja: celija ostaje prazna
    }
    return $map
}
# Tabela u izabranom formatu: Excel (Write-Xlsx), PDF ili oba ($pdf.Format = PDF / OBA; bez $pdf Excel). Kod OBA je PDF pored Excela
# (isti naziv, .pdf). Analitika: list u Excelu i prva strana PDF-a (3.64.0); Sumarno samo u Excelu.
function Write-MailTable([string]$path, [string]$sheet, [string[]]$heads, $rows, $layout, $extra, $pics, $pdf) {
    $fmt = 'XLSX'
    if ($null -ne $pdf -and @('PDF', 'OBA') -contains [string]$pdf.Format) { $fmt = [string]$pdf.Format }
    if ($fmt -ne 'PDF') { Write-Xlsx $path $sheet $heads $rows $layout $extra $pics }
    if ($fmt -eq 'XLSX') { return }
    $pp = $(if ($fmt -eq 'PDF') { $path } else { [IO.Path]::ChangeExtension($path, '.pdf') })
    if (-not ('CerPdf' -as [type])) { Add-CerType 'CerPdf' $CerPdfCs }
    $accent = $(if ($null -ne $TblLook) { [string]$TblLook.Base } elseif ($pdf.Accent) { [string]$pdf.Accent } else { '#E8830C' })     # 3.72.0
    $pd = ConvertTo-PdfData $heads $rows $layout $accent
    $px = $(if ($null -ne $pics -and [int]$pics.Px -gt 0) { [int]$pics.Px } else { 40 })
    $po = @{ Title = [string]$pdf.Title; Sub = [string]$pdf.Sub; Firm = [string]$pdf.Firm; Right = [string]$pdf.Right; Footer = [string]$pdf.Footer
             Landscape = [bool]$pdf.Landscape; Font = $(if ($pdf.Landscape) { 7.5 } else { 7 }); PicPt = [Math]::Max(24, [Math]::Min(72, [Math]::Round($px * 0.75, 1)))
             Pics = (Get-PdfPicMap $pics); Accent = $accent; Ana = $(if ($null -ne $extra) { $extra.Analytics } else { $null }) }
    [void](Write-CerPdf $pp $pd.Cols $pd.Rows $po)
}
# Excel prilog tabele: podaci za Brend / Objekti se ucitaju (upit u pozadini), sam prilog se pravi u pozadini
function Write-MailGridXlsx([string]$path, $m) {
    $o = Get-MailOptions $m
    # slike artikala (3.37.0): izabrana velicina (slike se ucitaju u kes, Prekini) ili prilog bez kolone Slika
    $data = $m.Data; $pics = $null
    if ($null -ne $data.Pics) {
        $px = Get-ExportPicPx $m
        Save-APicPx $px
        if ($px -gt 0) {
            if (-not (Initialize-APicFiles $m.Win $m.Conn ([string[]]$data.Pics.List))) { throw 'Prekinuto.' }
            $pics = @{ Px = $px; Files = (Get-APicFilesMap ([string[]]$data.Pics.List)) }
        } else { $rp = Remove-GridPicCols $data $o; $data = $rp.Data; $o = $rp.O }
    }
    $ex = $null
    if ($null -ne $o -and @('brend', 'dob', 'obj', 'klas1') -contains $o.G.Kind) { $ex = Get-MailExtraData $m $o.G.Kind }
    $kinds = $data.Kinds; if ($null -eq $kinds) { $kinds = $m.Kinds }
    # 3.63.0: PDF (umjesto Excela ili uz njega)
    $fmt = Get-MailFmt $m
    $pdf = $null
    if ($fmt -ne 'XLSX') {
        $pdf = @{ Format = $fmt; Title = [string]$m.Title; Sub = "Tabela iz Cer IT-a  ·  $(Format-GenRows $data.Rows.Count)"; Firm = (Get-MailFirmName $m.Conn)
                  Right = "Napravljeno $((Get-Date).ToString('dd.MM.yyyy HH:mm'))"; Footer = "Cer IT $AppVersion  ·  $([string]$m.Title)"
                  Landscape = (Get-MailPdfLand $m); Accent = $MailPdfAccent }
    }
    $a = @{ Path = $path; Sheet = [string]$m.Sheet; Title = [string]$m.Title; Sub = "Tabela iz Cer IT-a, $((Get-Date).ToString('dd.MM.yyyy. HH:mm'))"
            Heads = [string[]]$data.Heads; Rows = $data.Rows; Kinds = $kinds; O = $o; Idents = $data.Idents; Extra = $ex; Pics = $pics; Pdf = $pdf }
    $what = $(if ($fmt -eq 'PDF') { 'PDF prilog' } elseif ($fmt -eq 'OBA') { 'PDF i Excel prilog' } else { 'Excel prilog' })
    $out = Invoke-CerBackground $m.Win $MailBgWorker @((Get-XlsxBgDefs), (Get-XlsxBgVars), $a) "Pravim $what..." -Cancelable
    $r = $null
    if ($null -ne $out -and $out.Count -gt 0) { $r = $out[0] }
    if ($null -eq $r) { throw 'prilog nije napravljen.' }
    if (-not $r.Ok) { throw [string]$r.Error }
}
# Brend (kolona tabele ili atribut iz sifarnika), primarni dobavljac (3.32.0) i zaliha po izabranim objektima (3.32.0; bez
# izbora - objekti iz Podesavanja) za artikle iz tabele
function Get-MailExtraData($m, [string]$kind) {
    if ($kind -eq 'klas1') { return @{ PerRow = $m.Data.Klas; Table = $null } }               # klasifikacija iz tabele (3.35.2)
    if ($kind -eq 'brend' -and $null -ne $m.Data.Brands) { return @{ PerRow = $m.Data.Brands; Table = $null } }
    $skl = $StockWarehouses
    if ($kind -eq 'obj' -and $null -ne $m.ObjPk) {
        $skl = Get-ORepObjPicked $m.ObjPk
        if ($skl.Count -eq 0) { throw 'izaberi bar jedan objekat (Kolona: Objekti).' }
    }
    $hs = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($x in $m.Data.Idents) { if ($x) { [void]$hs.Add($x) } }
    if ($hs.Count -eq 0) { return @{ PerRow = $null; Table = $null } }
    $prm = @{ '@ids' = (New-OXmlParam $hs) }
    $sql = $sqlMailBrand
    if ($kind -eq 'dob') { $sql = $sqlMailSupplier }
    elseif ($kind -eq 'obj') { $sql = $sqlMailStock; $prm['@skl'] = (New-OXmlParam $skl) }
    Invoke-OSql $m.Conn $sql $prm 'table' 180
    return @{ PerRow = $null; Table = $state.ORes.Tables[0] }
}

# Dugme "Posalji na e-mail" ispod tabele: tabela kao Excel prilog (iste kolone i redoslijed kao Izvoz u Excel)
function Send-GridEmail($grid, [string]$title, $statusTb, $owner, $conn) {
    if ($null -eq $conn) { Set-Msg $statusTb 'Prvo učitaj podatke (Traži / Osvježi).' 'err'; return }
    Set-Busy $owner $true
    try { $data = Get-GridExport $grid } finally { Set-Busy $owner $false }
    if ($null -eq $data) { Set-Msg $statusTb 'Nema podataka za slanje: tabela je prazna ili nije učitana.' 'err'; return }
    Show-MailDialog @{ Title = $title; Head = 'Pošalji tabelu na e-mail'; Conn = $conn; Owner = $owner; Status = $statusTb; Ext = 'xlsx'; Data = $data
                       Sheet = ($title -replace '[\\/:\*\?\[\]]', '_')
                       Info = "Tabela '$title' kako je sada prikazana: $($data.Rows.Count) redova, $($data.NCols) kolona (iste kolone i redoslijed kao Izvoz u Excel)."
                       Body = "U prilogu je tabela $title ($($data.Rows.Count) redova)."
                       Make = { param($path, $m) Write-MailGridXlsx $path $m } }
}

# Stanje slanja na serveru (jedan upit): Stanje 0 = nema tabele zahtjeva, 2 = nema kolone za prilog, 3 = nema CC / BCC,
# 1 = sve postoji; Verzija = Posalji-Izvjestaje.ps1 na serveru (tekst), Ver = [version] ili $null; Krug = zadnji zavrsen krug
function Get-ORepServerInfo($conn) {
    Invoke-OSql $conn $sqlRepSrvInfo @{} 'table' 30
    $r = $state.ORes.Tables[0].Rows[0]
    $txt = ''
    if ($r['Verzija'] -isnot [System.DBNull]) { $txt = ([string]$r['Verzija']).Trim() }
    $vv = $null; $ver = $null
    if ([version]::TryParse(($txt -replace '[^\d\.]', ''), [ref]$vv)) { $ver = $vv }
    $krug = $null
    if ($r.Table.Columns.Contains('ZadnjiKrug') -and $r['ZadnjiKrug'] -isnot [System.DBNull]) { $krug = [datetime]$r['ZadnjiKrug'] }
    return @{ Stanje = [int]$r['Stanje']; Verzija = $txt; Ver = $ver; Krug = $krug }
}

# Prilog u privremeni fajl (Make prozora); greska se baca
function New-MailAttachment($m, [string]$path) {
    Set-Busy $m.Win $true
    try {
        & $m.Make $path $m
        if (-not (Test-Path -LiteralPath $path)) { throw 'prilog nije napravljen.' }
    } finally { Set-Busy $m.Win $false }
}
function Set-MailBusy($m, [bool]$on) {
    $m.Busy = $on
    foreach ($b in @($m.MlSend, $m.MlPreview)) { if ($null -ne $b) { $b.IsEnabled = -not $on } }
}
# Naziv priloga iz polja (bez zabranjenih znakova, sa nastavkom)
function Get-MailFileName($m) {
    $fname = ($m.MlFile.Text.Trim() -replace '[\\/:\*\?"<>\|]', '_')
    if (-not $fname) { $fname = "Prilog.$($m.Ext)" }
    if ($fname -notmatch "\.$($m.Ext)$") { $fname += ".$($m.Ext)" }
    return $fname
}
# 3.46.0: vise priloga - polje za naziv priloga se sakrije (nazivi po pravilu desno)
function Update-MailSplitFileUi($m, [int]$n) {
    if ($null -eq $m.MlFilesNote) { return }
    $on = ($n -gt 0)
    Show-Visible $m.MlFile (-not $on); Show-Visible $m.MlFileLabel (-not $on)
    Show-Visible $m.MlFilesNote $on
    if ($on) { $m.MlFilesNote.Text = "Prilozi: $(Get-CerFilesWord $n) (Excel), u jednom mejlu - nazivi po pravilu desno (Naziv fajlova)." }
    $m.MlPreview.ToolTip = $(if ($on) { 'Napravi sve priloge u privremeni folder i otvori ga - ovako će izgledati prilozi u mejlu' } else { Get-MailPrevTip $m })
}
# Excel prilozi po grupama u folder $dir (nazivi po pravilu); vraca putanje
function New-MailSplitFiles($m, $key, [string]$dir) {
    $groups = Get-CerSplitGroups $m.Data.Rows $key $m.Data.Klas
    $rule = $(if ($null -ne $m.SplitBox) { $m.SplitBox.Text } else { Get-CerSplitRule })
    $names = Get-CerSplitNames $rule (Get-ExportSplitCtx $m $key) $groups
    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
    $paths = [string[]]@($names | ForEach-Object { Join-Path $dir ($_ + '.xlsx') })
    $o = Get-MailOptions $m
    Set-Busy $m.Win $true
    try { $res = Write-CerXlsxSplit $m.Win $m.Data $o $m $key $groups $paths ([string]$m.Title) $m.Conn 'Pravim Excel prilog' }
    finally { Set-Busy $m.Win $false }
    if ($res.Stopped) { throw 'Prekinuto.' }
    if ($res.Errs.Count) { throw ((@($res.Errs | Select-Object -First 2)) -join ' | ') }
    return , $paths
}
# Svi prilozi u jedan zip (jedan zahtjev serveru; server 1.23.0 ga raspakuje u posebne priloge); vraca broj priloga
function New-MailSplitZip($m, $key, [string]$zipPath) {
    $dir = Join-Path ([IO.Path]::GetDirectoryName($zipPath)) ([IO.Path]::GetFileNameWithoutExtension($zipPath))
    try {
        $paths = New-MailSplitFiles $m $key $dir
        Write-MailZip $zipPath $paths
        return $paths.Count
    } finally { Remove-Item -LiteralPath $dir -Recurse -Force -ErrorAction SilentlyContinue }
}
# "Pregled priloga": napravi prilog kao za slanje i otvori ga (Excel / PDF)
function Invoke-MailPreview {
    $m = $state.MailDlg
    if ($null -eq $m -or $m.Busy -or $null -eq $m.Make) { return }
    $sk = Get-ExportSplitKey $m
    if ($null -ne $sk) {
        # 3.46.0: vise priloga - fajlovi u privremeni folder, pa se otvori folder
        $dir = Get-CerAttachPath ('Pregled priloga {0}' -f (Get-Date).ToString('yyyy-MM-dd HHmmss'))
        Set-MailBusy $m $true
        try {
            $paths = New-MailSplitFiles $m $sk $dir
            Start-Process -FilePath $dir
            Set-Msg $m.MlStatus "Pregled priloga: $(Get-CerFilesWord $paths.Count) u folderu koji je otvoren - ovako će izgledati prilozi u mejlu." 'text' -NoToast
        }
        catch { Set-Msg $m.MlStatus ('Pregled se ne može napraviti: ' + $_.Exception.Message) 'err' -NoToast }
        finally { Set-MailBusy $m $false }
        return
    }
    $base = [IO.Path]::GetFileNameWithoutExtension((Get-MailFileName $m))
    $path = Get-CerAttachPath ("{0} - pregled {1}.{2}" -f $base, (Get-Date).ToString('HHmmss'), $m.Ext)
    Set-MailBusy $m $true
    try {
        New-MailAttachment $m $path
        if ((Get-MailFmt $m) -eq 'OBA') {
            # 3.63.0: PDF i Excel - oba fajla (PDF je pored Excela, isti naziv)
            $pp = [IO.Path]::ChangeExtension($path, '.pdf')
            if (Test-Path -LiteralPath $pp) { Start-Process -FilePath $pp }
            Start-Process -FilePath $path
            Set-Msg $m.MlStatus "Pregled priloga je otvoren ($([IO.Path]::GetFileName($pp)) i $([IO.Path]::GetFileName($path))) - ovako će izgledati prilozi u mejlu." 'text' -NoToast
        } else {
            Start-Process -FilePath $path
            Set-Msg $m.MlStatus "Pregled priloga je otvoren ($([IO.Path]::GetFileName($path))) - ovako će izgledati prilog u mejlu." 'text' -NoToast
        }
    }
    catch { Set-Msg $m.MlStatus ('Pregled se ne može napraviti: ' + $_.Exception.Message) 'err' -NoToast }
    finally { Set-MailBusy $m $false }
}

function Invoke-MailSend {
    $m = $state.MailDlg
    if ($null -eq $m -or $m.Busy) { return }
    # adrese: cipovi + upisano; provjera
    $lists = @{}
    foreach ($k in @('To', 'Cc', 'Bcc')) { $lists[$k] = Get-ORepRecipients ((Get-MailBoxAddrs $m[$k]) -join '; ') }
    $bad = @($lists.To.Bad + $lists.Cc.Bad + $lists.Bcc.Bad)
    if ($bad.Count -gt 0) { Set-Msg $m.MlStatus ('Neispravne adrese: ' + ($bad -join ', ')) 'err'; return }
    if ($lists.To.Ok.Count -eq 0) { Set-Msg $m.MlStatus 'Dodaj bar jednog primaoca.' 'err'; [void]$m.To.Input.Focus(); return }
    $to = @($lists.To.Ok); $cc = @($lists.Cc.Ok | Where-Object { $to -notcontains $_ }); $bcc = @($lists.Bcc.Ok | Where-Object { $to -notcontains $_ -and $cc -notcontains $_ })
    $subj = $m.MlSubject.Text.Trim()
    if (-not $subj) { Set-Msg $m.MlStatus 'Upiši naslov.' 'err'; return }
    $fname = Get-MailFileName $m
    # server: tabela zahtjeva, kolone za CC / BCC i verzija Posalji-Izvjestaje.ps1 (CC / BCC salje 1.11.0+)
    try { $si = Get-ORepServerInfo $m.Conn } catch { Set-Msg $m.MlStatus ('Greška: ' + $_.Exception.Message) 'err'; return }
    $ok = $si.Stanje
    if ($ok -eq 0) { Set-Msg $m.MlStatus "Slanje mejlova nije instalirano u ovoj bazi: pokreni 'SETUP - Izvjestaji komercijalistima.sql'." 'err'; return }
    if ($ok -eq 2) { Set-Msg $m.MlStatus "Pokreni ponovo 'SETUP - Izvjestaji komercijalistima.sql' (dodaje slanje tabela mejlom)." 'err'; return }
    # 3.46.0: vise priloga u jednom mejlu (zip koji server raspakuje) - Posalji-Izvjestaje.ps1 1.23.0
    $sk = Get-ExportSplitKey $m
    $both = ($null -eq $sk -and (Get-MailFmt $m) -eq 'OBA')                 # 3.63.0: PDF i Excel = dva priloga (zip)
    if (($null -ne $sk -or $both) -and -not ($null -ne $si.Ver -and $si.Ver -ge [version]'1.23.0')) {
        Set-Msg $m.MlStatus ("Više priloga u jednom mejlu šalje Posalji-Izvjestaje.ps1 1.23.0, a na serveru je $(if ($si.Verzija) { $si.Verzija } else { 'starija verzija' }). " +
                             "Zamijeni skriptu na serveru (C:\CEROVO\Izvjestaji) - ili izaberi $(if ($both) { 'PDF ili Excel' } else { 'Jedan prilog' }).") 'err'
        return
    }
    $useCc = ($cc.Count + $bcc.Count) -gt 0
    if ($useCc -and $ok -eq 3) { Set-Msg $m.MlStatus "Za CC i BCC pokreni ponovo 'SETUP_-_Izvjestaji_komercijalistima.sql' na serveru (dodaje kolone za kopije) - ili ukloni CC / BCC." 'err'; return }
    if ($useCc -and -not ($null -ne $si.Ver -and $si.Ver -ge [version]'1.11.0')) {
        Set-Msg $m.MlStatus ("Na serveru radi Posalji-Izvjestaje.ps1 $(if ($si.Verzija) { $si.Verzija } else { 'starija od 1.11.0' }), koja ne šalje CC i BCC. Zamijeni je verzijom 1.11.0 " +
                             "i pošalji test mejl (Izvještaji - Podešavanja slanja), pa ponovo - ili ukloni CC / BCC.") 'err'
        return
    }
    # prilog, u trenutku slanja (kako je sada prikazano) - Excel tabele se pravi u pozadini
    $tmp = Get-CerAttachPath ("mail_{0}.{1}" -f [guid]::NewGuid().ToString('N'), $(if ($null -ne $sk -or $both) { 'zip' } else { $m.Ext }))
    $nParts = 1
    Set-MailBusy $m $true
    try {
        try {
            if ($null -ne $sk) {
                $nParts = New-MailSplitZip $m $sk $tmp
                $fname = [IO.Path]::GetFileNameWithoutExtension($fname) + '.zip'          # server raspakuje: svaki fajl je poseban prilog
            } elseif ($both) {
                $nParts = New-MailBothZip $m $tmp ([IO.Path]::GetFileNameWithoutExtension($fname))
                $fname = [IO.Path]::GetFileNameWithoutExtension($fname) + '.zip'
            } else { New-MailAttachment $m $tmp }
            $bytes = [IO.File]::ReadAllBytes($tmp)
        } catch { Set-Msg $m.MlStatus ('Prilog se ne može napraviti: ' + $_.Exception.Message) 'err' -NoToast; return }
        finally { Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue }
        if ($bytes.Length -gt 20MB) { Set-Msg $m.MlStatus "Prilog je prevelik za mejl ($([Math]::Round($bytes.Length / 1MB, 1)) MB). Suzi pretragu ili smanji kolone$(if ($null -ne $m.Data -and $null -ne $m.Data.Pics) { ', ili izaberi manju veličinu slika (ili Bez slika)' })." 'err'; return }
        $pr = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = $null }
        $pr.Value = $bytes
        $nv = { param($v, $n) @{ Type = [System.Data.SqlDbType]::NVarChar; Size = $n; Value = [string]$v } }
        $prm = @{ '@to' = (& $nv ($to -join '; ') 1000); '@s' = (& $nv $subj 200); '@b' = (& $nv $m.MlBody.Text.Trim() -1)
                  '@f' = (& $nv $fname 200); '@p' = $pr; '@u' = (New-OVarchar $LoginUser 128) }
        if ($ok -eq 1) {
            $prm['@cc'] = (& $nv ($cc -join '; ') 1000); $prm['@bcc'] = (& $nv ($bcc -join '; ') 1000)
            $sql = "SET NOCOUNT ON; INSERT INTO dbo._Izvjestaji_Zahtjevi (acTip, acPrimaoci, acCc, acBcc, acNaslov, acTekst, acPrilogNaziv, acPrilog, acUserIns) OUTPUT inserted.anId VALUES ('PRILOG', @to, NULLIF(@cc, N''), NULLIF(@bcc, N''), @s, @b, @f, @p, @u);"
        } else {
            $sql = "SET NOCOUNT ON; INSERT INTO dbo._Izvjestaji_Zahtjevi (acTip, acPrimaoci, acNaslov, acTekst, acPrilogNaziv, acPrilog, acUserIns) OUTPUT inserted.anId VALUES ('PRILOG', @to, @s, @b, @f, @p, @u);"
        }
        try {
            Invoke-OSql $m.Conn $sql $prm 'table' 120
            $id = [int]$state.ORes.Tables[0].Rows[0]['anId']
        } catch { Set-Msg $m.MlStatus ('Greška, zahtjev nije upisan: ' + $_.Exception.Message) 'err'; return }
        $val = ($to -join ', ') + $(if ($cc.Count) { '; CC: ' + ($cc -join ', ') }) + $(if ($bcc.Count) { '; BCC: ' + ($bcc -join ', ') })
        Write-AuditLog "MAIL    [$($m.Conn.Server) / $($m.Conn.Database)]  '$($m.Title)' ($fname$(if ($null -ne $sk) { ", $nParts priloga po: $($sk.Text)" } elseif ($both) { ', PDF i Excel' })) -> $val"
        if ($null -ne $sk) {
            if ($null -eq $state.MailSplitMem) { $state.MailSplitMem = @{} }
            $state.MailSplitMem[$m.Title] = [string]$m.ExSplit.SelectedItem
            if ($null -ne $m.SplitBox) { Save-CerSplitRule $m.SplitBox.Text }
        } elseif ($null -ne $state.MailSplitMem -and $null -ne $m.SplitKeys -and $m.SplitKeys.Count -gt 1) { $state.MailSplitMem[$m.Title] = [string]$m.ExSplit.SelectedItem }
        Save-MailFmt $m
        $job = Start-ORepJob $m.Conn
    }
    finally { Set-MailBusy $m $false }
    # ne ceka se server: prozor se zatvara, rezultat stize kao obavjestenje (Start-MailWatch)
    $m.Sent = $true
    $m.Result = "'$($m.Title)'$(if ($nParts -gt 1) { " ($nParts priloga)" }) je predato serveru za slanje na: $val" + $(if ($job.Ok) { ' - stiže za par sekundi.' } else { ' - server ga šalje u sljedećem krugu.' })
    $m.Watch = @{ Conn = $m.Conn; Id = $id; Title = [string]$m.Title; Val = $val; Max = $(if ($job.Ok) { 300 } else { 960 })
                  Retry = @{ To = [string[]]$to; Cc = [string[]]$cc; Bcc = [string[]]$bcc; Subject = $subj; Body = $m.MlBody.Text; Why = '' } }
    $m.Win.Close()
}
# Rezultat slanja u pozadini: upit (u pozadinskom runspace-u, bez cekanja) svakih 2,5 s dok server ne obradi zahtjev
function Start-MailWatch($w) {
    $w.Started = Get-Date; $w.Ps = $null; $w.H = $null
    if ($null -eq $state.MailWatches) { $state.MailWatches = New-Object System.Collections.ArrayList }
    $tm = New-Object System.Windows.Threading.DispatcherTimer
    $tm.Interval = [TimeSpan]::FromMilliseconds(2500)
    $tm.Tag = $w
    $tm.Add_Tick({ param($s, $e) try { Step-MailWatch $s } catch { try { Stop-MailWatch $s } catch { } } })
    [void]$state.MailWatches.Add($tm)
    $tm.Start()
}
function Stop-MailWatch($tm) {
    $tm.Stop()
    [void]$state.MailWatches.Remove($tm)
    $w = $tm.Tag
    if ($null -ne $w.Ps) { try { $w.Ps.Dispose() } catch { }; $w.Ps = $null }
}
function Step-MailWatch($tm) {
    $w = $tm.Tag
    if ($state.AppClosing) { Stop-MailWatch $tm; return }
    if ($null -ne $w.Ps) {
        if (-not $w.H.IsCompleted) { return }
        $out = $null
        try { $out = $w.Ps.EndInvoke($w.H) } catch { $out = $null }
        try { $w.Ps.Dispose() } catch { }
        $w.Ps = $null
        $r = $null
        if ($null -ne $out -and $out.Count -gt 0) { $r = $out[0] }
        if ($null -ne $r -and $r.Ok -and $r.Value.Tables.Count -gt 0 -and $r.Value.Tables[0].Rows.Count -gt 0) {
            $row = $r.Value.Tables[0].Rows[0]
            if ($row['adObradjeno'] -isnot [System.DBNull]) {
                Stop-MailWatch $tm
                Complete-MailWatch $w ([string]$row['acStatus']) ([string]$row['acPoruka'])
                return
            }
        }
    }
    if (((Get-Date) - $w.Started).TotalSeconds -gt $w.Max) {
        Stop-MailWatch $tm
        Set-Msg $w.Status "Zahtjev za slanje '$($w.Title)' je upisan; server ga šalje u sljedećem krugu (rezultat u logu Izvještaja)." 'text' -NoToast
        return
    }
    $ps = [PowerShell]::Create()
    $ps.RunspacePool = $OPool
    $prm = New-Object System.Collections.ArrayList
    [void]$prm.Add(@{ Name = '@id'; Type = [System.Data.SqlDbType]::Int; Size = 0; Value = [int]$w.Id })
    [void]$ps.AddScript($OSqlWorker.ToString()).AddArgument($w.Conn).AddArgument((Get-CerAuth)).AddArgument([bool]$SqlEncrypt).AddArgument(
        'SELECT adObradjeno, acStatus, acPoruka FROM dbo._Izvjestaji_Zahtjevi WHERE anId = @id;').AddArgument($prm).AddArgument('table').AddArgument(30)
    $w.Ps = $ps
    $w.H = $ps.BeginInvoke()
}
function Complete-MailWatch($w, [string]$status, [string]$poruka) {
    if ($status -eq 'OK') {
        $t = "'$($w.Title)' je poslato na: $($w.Val)"
        Set-Msg $w.Status $t 'ok' -NoToast
        Show-Toast $t 'ok' $w.Owner 'Mejl je poslat'
        return
    }
    $t = "Slanje '$($w.Title)' NEUSPJELO: $poruka"
    Set-Msg $w.Status ($t + ' Otvori ponovo Pošalji na e-mail - adrese i naslov su sačuvani.') 'err' -NoToast
    Show-Toast $t 'err' $w.Owner 'Mejl nije poslat'
    if ($null -eq $state.MailRetry) { $state.MailRetry = @{} }
    $w.Retry.Why = $(if ($poruka) { $poruka.TrimEnd('.') + '.' } else { 'server je vratio grešku.' })
    $state.MailRetry[$w.Title] = $w.Retry
}

# ---------- Izvoz u Excel (3.32.0): izbor izgleda tabele kao u "Posalji na e-mail", sa malim pregledom ----------
# Ista imena elemenata (Ml*) i isti kod kao prozor za mejl ($state.MailDlg za vrijeme prozora). Vraca @{ O = izgled ili $null
# (obicna tabela); M = kontekst (kolone, izabrani objekti) } ili $null (Otkazi). Izbor se pamti po tabeli dok je Cer IT otvoren.
$exportXaml = Get-CerText 'xaml\export.xaml'
function Show-ExportOptions($data, [string]$title, $owner, $conn) {
    $w = New-WpfWindow $exportXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $m = @{ Win = $w; Conn = $conn; Title = $title; Data = $data; Sheet = ($title -replace '[\\/:\*\?\[\]]', '_'); Ok = $false }
    foreach ($n in @('ExHead', 'ExInfo', 'ExOk', 'ExSplit', 'ExSplitLbl', 'ExSplitHint', 'ExSplitName', 'MlOptCard', 'MlLayout', 'MlGroupCol', 'MlObjPanel', 'MlObjHost', 'MlValCol', 'MlAna', 'MlSum', 'MlTot', 'MlOptHint', 'MlPrevHost', 'MlStatus', 'MlPicPanel', 'MlPicSize', 'MlPicHint', 'MlTblHost')) { $m[$n] = $w.FindName($n) }
    $prev = $state.MailDlg
    $state.MailDlg = $m
    try {
        $m.ExInfo.Text = "Tabela '$title' kako je sada prikazana: $($data.Rows.Count) redova, $($data.NCols) kolona (kolone, filteri i sortiranje kao na ekranu). Izaberi izgled tabele, pa Izvezi u Excel."
        Initialize-MailOptions $m
        if ($m.MlOptCard.Visibility -ne 'Visible') { return @{ O = $null; M = $m; Split = $null } }      # nema kolone za grupe: obicna tabela, bez pitanja
        Initialize-ExportSplit $m
        $wa = Get-WindowWorkArea $owner
        $w.Width = [Math]::Max(820, [Math]::Min(1180, $wa.Width - 40)); $w.Height = [Math]::Max(520, [Math]::Min(760, $wa.Height - 40))
        $m.ExOk.Add_Click({
            $d = $state.MailDlg
            if ($d.MlObjPanel.Visibility -eq 'Visible' -and $null -ne $d.ObjPk -and (Get-ORepObjPicked $d.ObjPk).Count -eq 0) { Set-Msg $d.MlStatus 'Izaberi bar jedan objekat (Kolona: Objekti).' 'err' -NoToast; return }
            if ($null -ne $d.Data.Pics -and $d.MlPicPanel.Visibility -eq 'Visible') { $d.PicPx = Get-ExportPicPx $d; Save-APicPx $d.PicPx }      # slike (3.37.0)
            $d.Ok = $true; $d.Win.Close()
        })
        $w.Add_ContentRendered({ [void]$state.MailDlg.ExOk.Focus() })
        [void]$w.ShowDialog()
    } finally { $state.MailDlg = $prev }
    if (-not $m.Ok) { return $null }
    $sk = Get-ExportSplitKey $m
    if ($null -eq $state.ExportSplitMem) { $state.ExportSplitMem = @{} }
    if ($null -ne $m.ExSplit) { $state.ExportSplitMem[$title] = [string]$m.ExSplit.SelectedItem }
    $rule = ''
    if ($null -ne $sk -and $null -ne $m.SplitBox) { $rule = $m.SplitBox.Text.Trim(); Save-CerSplitRule $rule }       # 3.46.0: pravilo za nazive
    return @{ O = (Get-MailOptions $m); M = $m; Split = $sk; Rule = $rule }
}

# ---------- Izvoz u vise fajlova (3.45.0): poseban Excel / PDF fajl za svaku vrijednost izabrane kolone ----------
# Kljuc: @{ Kind = 'col' (kolona tabele, Idx) | 'klas1' (primarna klasifikacija: P01 iz P01-01-01, iz $klas po redu)
#          | 'pic' (3.46.0: Slika artikla - Sa slikom / Bez slike, kolona slike Idx); Text }
# Naziv fajla (3.46.0): pravilo sa oznakama {Naslov} - {Vrijednost}... (config.ini [Izvoz] NazivFajlova); prazna vrijednost = (bez vrijednosti)
$CerSplitNone = 'Jedan fajl (sve zajedno, kao do sad)'
$CerSplitEmpty = '(bez vrijednosti)'
function Get-CerSplitGroups($rows, $key, $klas) {
    $map = @{}
    $order = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $rows.Count; $i++) {
        $name = ''
        if ($key.Kind -eq 'klas1') {
            if ($null -ne $klas -and $i -lt @($klas).Count) { $t = ([string]$klas[$i]).Trim(); if ($t) { $name = $t.Split('-')[0].Trim() } }
        } elseif ($key.Kind -eq 'pic') {
            $v = $rows[$i][[int]$key.Idx]
            $name = $(if ($v -is [string] -and $v.StartsWith($APicMark)) { 'Sa slikom' } else { 'Bez slike' })
        } else {
            $v = $rows[$i][[int]$key.Idx]
            if ($null -ne $v -and $v -isnot [System.DBNull]) { $name = $(if ($v -is [datetime]) { $v.ToString('dd.MM.yyyy') } else { ([string]$v).Trim() }) }
        }
        $k = $name.ToUpperInvariant()
        $g = $map[$k]
        if ($null -eq $g) {
            $g = @{ Name = $(if ($name) { $name } else { $CerSplitEmpty }); Empty = (-not $name); Idx = (New-Object 'System.Collections.Generic.List[int]')
                    Ord = $(if ($name -eq 'Bez slike' -and $key.Kind -eq 'pic') { 1 } else { 0 }) }
            $map[$k] = $g; [void]$order.Add($g)
        }
        $g.Idx.Add($i)
    }
    $sorted = @($order | Sort-Object @{ Expression = { [int]$_.Empty } }, @{ Expression = { [int]$_.Ord } }, @{ Expression = { $_.Name } })
    return , $sorted
}
# "1 fajl", "3 fajla", "12 fajlova"
function Get-CerFilesWord([int]$n) {
    if ($n % 10 -eq 1 -and $n % 100 -ne 11) { return "$n fajl" }
    if ($n % 10 -ge 2 -and $n % 10 -le 4 -and ($n % 100 -lt 12 -or $n % 100 -gt 14)) { return "$n fajla" }
    return "$n fajlova"
}
function Get-CerSplitHint($groups) {
    $n = @($groups).Count
    $parts = @(foreach ($g in @($groups | Select-Object -First 8)) { "$($g.Name) ($($g.Idx.Count))" })
    return (Get-CerFilesWord $n) + ': ' + ($parts -join ', ') + $(if ($n -gt 8) { ', ...' } else { '' }) + '.'
}
# ---------- 3.46.0: pravilo za nazive fajlova (Izvoz u Excel / PDF i prilozi mejla u vise fajlova) ----------
# Oznake u viticastim zagradama se zamijene za svaki fajl; ostali tekst ostaje. Pravilo se pamti (config.ini [Izvoz] NazivFajlova).
$CerSplitNameDef = '{Naslov} - {Vrijednost}'
$CerSplitTokens = [ordered]@{
    Vrijednost = 'vrijednost po kojoj je fajl (npr. P01, Sa slikom)'; Naslov = 'naslov tabele'; Kolona = 'po čemu se dijeli (npr. Primarna klasifikacija)'
    Datum = 'datum izvoza (2026-12-31)'; Vrijeme = 'vrijeme izvoza (0930)'; Baza = 'baza'; Redova = 'broj redova u fajlu'; Rb = 'redni broj fajla (01, 02...)'
}
function Get-CerSplitRule {
    $r = ([string]$state.ColPrefs['__NazivFajlova']).Trim()
    if (-not $r) { $r = $CerSplitNameDef }
    return $r
}
function Save-CerSplitRule([string]$rule) {
    $rule = $rule.Trim(); if (-not $rule) { $rule = $CerSplitNameDef }
    if ($rule -eq (Get-CerSplitRule)) { return }
    $v = $(if ($rule -eq $CerSplitNameDef) { '' } else { $rule })
    if (Update-IniFile $IniFile @{ 'Izvoz/NazivFajlova' = $v }) { $state.ColPrefs['__NazivFajlova'] = $v }
}
# Nazivi fajlova (bez nastavka) za grupe: zabranjeni znakovi -> _, najvise 150 znakova, isti naziv dva puta -> (2).
# $ctx = @{ Title; Col; Db; When }
function Get-CerSplitNames([string]$rule, $ctx, $groups) {
    if (-not $rule.Trim()) { $rule = $CerSplitNameDef }
    $n = @($groups).Count
    $w = [Math]::Max(2, ([string]$n).Length)
    $when = $(if ($ctx.When -is [datetime]) { $ctx.When } else { Get-Date })
    $rx = New-Object System.Text.RegularExpressions.Regex ('\{([^{}]*)\}')
    $ms = $rx.Matches($rule)
    $used = @{}
    $out = New-Object System.Collections.ArrayList
    $i = 0
    foreach ($g in $groups) {
        $i++
        $vals = @{ vrijednost = [string]$g.Name; naslov = [string]$ctx.Title; kolona = [string]$ctx.Col; datum = $when.ToString('yyyy-MM-dd'); vrijeme = $when.ToString('HHmm')
                   baza = [string]$ctx.Db; redova = [string]$g.Idx.Count; rb = ([string]$i).PadLeft($w, '0') }
        $sb = New-Object System.Text.StringBuilder
        $pos = 0
        foreach ($m in $ms) {
            [void]$sb.Append($rule.Substring($pos, $m.Index - $pos))
            $k = $m.Groups[1].Value.Trim().ToLowerInvariant()
            if ($vals.ContainsKey($k)) { [void]$sb.Append($vals[$k]) } else { [void]$sb.Append($m.Value) }
            $pos = $m.Index + $m.Length
        }
        [void]$sb.Append($rule.Substring($pos))
        $nm = (($sb.ToString() -replace '[\\/:\*\?"<>\|\x00-\x1f]', '_') -replace '\s+', ' ').Trim().TrimEnd('.').Trim()
        if ($nm.Length -gt 150) { $nm = $nm.Substring(0, 150).Trim() }
        if (-not $nm) { $nm = 'Fajl' }
        $f = $nm; $k2 = 2
        while ($used.ContainsKey($f.ToUpperInvariant())) { $f = "$nm ($k2)"; $k2++ }
        $used[$f.ToUpperInvariant()] = $true
        [void]$out.Add($f)
    }
    return , [string[]]$out.ToArray()
}
# Primjer naziva ispod pravila (prva tri fajla) i upozorenja: nepoznata oznaka, pravilo bez {Vrijednost} / {Rb}
function Get-CerSplitPreview([string]$rule, $ctx, $groups, [string]$ext) {
    $names = Get-CerSplitNames $rule $ctx $groups
    if ($names.Count -eq 0) { return '' }
    $t = 'Primjer: ' + ((@($names | Select-Object -First 3) | ForEach-Object { "$_.$ext" }) -join '   ·   ') + $(if ($names.Count -gt 3) { '   ...' } else { '' })
    $keys = @($CerSplitTokens.Keys)
    $bad = @(foreach ($m in ([regex]'\{([^{}]*)\}').Matches($rule)) { if ($keys -notcontains $m.Groups[1].Value.Trim()) { $m.Value } })
    if ($bad.Count) { $t += "`nNepoznata oznaka: " + (($bad | Select-Object -Unique) -join ', ') + ' (ostaje kao tekst).' }
    if ($rule -notmatch '(?i)\{\s*(vrijednost|rb)\s*\}' -and @($groups).Count -gt 1) { $t += "`nBez {Vrijednost} ili {Rb} nazivi se razlikuju samo po (2), (3)..." }
    return $t
}
# Polje za pravilo, dugmad sa oznakama (ubace oznaku na mjesto kursora) i primjer; $onChange se pozove poslije svake izmjene
function Initialize-CerSplitNameUi($panel, [scriptblock]$onChange) {
    if ($null -eq $panel) { return $null }
    $panel.Children.Clear()
    $lbl = New-Object System.Windows.Controls.TextBlock
    $lbl.Text = 'Naziv fajlova (pravilo)'
    $ls = $panel.TryFindResource('Label'); if ($ls -is [System.Windows.Style]) { $lbl.Style = $ls }
    $box = New-Object System.Windows.Controls.TextBox
    $box.MaxLength = 200
    $box.Text = Get-CerSplitRule
    $box.ToolTip = 'Oznake u vitičastim zagradama se zamijene za svaki fajl, ostali tekst ostaje. Pravilo se pamti.'
    $wrap = New-Object System.Windows.Controls.WrapPanel
    $wrap.Margin = New-Object System.Windows.Thickness(0, 6, 0, 0)
    foreach ($k in @($CerSplitTokens.Keys) + @('')) {
        $b = New-Object System.Windows.Controls.Button
        $b.Height = 24; $b.MinHeight = 24; $b.FontSize = 11.5; $b.Focusable = $false
        $b.Padding = New-Object System.Windows.Thickness(8, 0, 8, 0); $b.Margin = New-Object System.Windows.Thickness(0, 0, 6, 6)
        $b.Tag = $box
        if ($k) {
            $b.Content = '{' + $k + '}'; $b.ToolTip = 'Ubaci: ' + $CerSplitTokens[$k]
            $b.Add_Click({
                param($s, $e)
                $tb = $s.Tag; $t = [string]$s.Content
                $i = $(if ($tb.IsKeyboardFocusWithin -or $tb.CaretIndex -gt 0) { $tb.CaretIndex } else { $tb.Text.Length })
                $tb.Text = $tb.Text.Insert($i, $t); $tb.CaretIndex = $i + $t.Length
                [void]$tb.Focus()
            })
        } else {
            $b.Content = 'Podrazumijevano'; $b.ToolTip = 'Vrati pravilo ' + $CerSplitNameDef
            $b.Add_Click({ param($s, $e) $s.Tag.Text = $CerSplitNameDef; $s.Tag.CaretIndex = $s.Tag.Text.Length })
        }
        [void]$wrap.Children.Add($b)
    }
    $prev = New-Object System.Windows.Controls.TextBlock
    $prev.FontSize = 11; $prev.TextWrapping = 'Wrap'; $prev.Margin = New-Object System.Windows.Thickness(0, 2, 0, 0)
    $prev.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    foreach ($x in @($lbl, $box, $wrap, $prev)) { [void]$panel.Children.Add($x) }
    $box.Tag = $onChange
    $box.Add_TextChanged({ param($s, $e) if ($s.Tag -is [scriptblock]) { & $s.Tag } })
    return @{ Box = $box; Prev = $prev }
}
# Izbor foldera za vise fajlova (prozor foldera Windowsa, vlasnik = prozor aplikacije)
function Select-CerFolder($owner, [string]$desc, [string]$start) {
    Add-Type -AssemblyName System.Windows.Forms
    $fb = New-Object System.Windows.Forms.FolderBrowserDialog
    $fb.Description = $desc
    $fb.ShowNewFolderButton = $true
    $fb.SelectedPath = $(if ($start -and (Test-Path -LiteralPath $start -PathType Container)) { $start } else { [Environment]::GetFolderPath('MyDocuments') })
    $nw = $null
    try {
        $res = $null
        try {
            if ($null -ne $owner) {
                $h = (New-Object System.Windows.Interop.WindowInteropHelper($owner)).Handle
                if ($h -ne [IntPtr]::Zero) { $nw = New-Object System.Windows.Forms.NativeWindow; $nw.AssignHandle($h) }
            }
        } catch { $nw = $null }
        $res = $(if ($null -ne $nw) { $fb.ShowDialog($nw) } else { $fb.ShowDialog() })
        if ($res -ne [System.Windows.Forms.DialogResult]::OK) { return $null }
        return $fb.SelectedPath
    } finally {
        if ($null -ne $nw) { try { $nw.ReleaseHandle() } catch { } }
        $fb.Dispose()
    }
}
function Confirm-CerSplitOverwrite($owner, [string[]]$paths) {
    $ex = @($paths | Where-Object { Test-Path -LiteralPath $_ })
    if ($ex.Count -eq 0) { return $true }
    return (Show-Confirm $owner 'Izvoz u više fajlova' ("U folderu već postoji $($ex.Count) od $($paths.Count) fajlova sa tim nazivima (npr. $([IO.Path]::GetFileName($ex[0]))).`r`n`r`nZamijeniti ih?") 'Zamijeni' $true)
}
# podskup redova / vrijednosti po redu (indeksi grupe)
function Select-CerRows($list, $idx) {
    $r = New-Object System.Collections.ArrayList($idx.Count)
    foreach ($i in $idx) { [void]$r.Add($list[$i]) }
    return , $r
}
function Select-CerStrings($arr, $idx) {
    if ($null -eq $arr) { return $null }
    $r = New-Object 'string[]' $idx.Count
    $j = 0; foreach ($i in $idx) { $r[$j] = [string]$arr[$i]; $j++ }
    return , $r
}
# Excel: izbor u prozoru Izvoz u Excel i Posalji na e-mail (kolone kao za grupe: tekstualne kolone tabele i Primarna
# klasifikacija; 3.46.0: i Slika artikla) i pravilo za nazive fajlova
function Initialize-ExportSplit($m) {
    if ($null -eq $m.ExSplit) { return }
    $isMail = ($null -ne $m.MlSend)
    $pre = $(if ($isMail) { 'Poseban prilog za svaku vrijednost: ' } else { 'Poseban fajl za svaku vrijednost: ' })
    $m.SplitKeys = New-Object System.Collections.ArrayList
    [void]$m.SplitKeys.Add($null); [void]$m.ExSplit.Items.Add($(if ($isMail) { 'Jedan prilog (sve zajedno, kao do sad)' } else { $CerSplitNone }))
    foreach ($g in $m.GroupKeys) {
        if ($g.Kind -ne 'col' -and $g.Kind -ne 'klas1') { continue }
        [void]$m.SplitKeys.Add($g); [void]$m.ExSplit.Items.Add($pre + $g.Text)
    }
    if ($null -ne $m.Data.Pics -and @($m.Data.Pics.Cols).Count -gt 0) {
        [void]$m.SplitKeys.Add(@{ Kind = 'pic'; Idx = [int]@($m.Data.Pics.Cols)[0]; Text = 'Slika artikla' })
        [void]$m.ExSplit.Items.Add($(if ($isMail) { 'Poseban prilog za Sliku artikla (sa slikom / bez slike)' } else { 'Poseban fajl za Sliku artikla (sa slikom / bez slike)' }))
    }
    if ($m.SplitKeys.Count -le 1) { foreach ($x in @($m.ExSplit, $m.ExSplitLbl, $m.ExSplitName)) { if ($null -ne $x) { Show-Visible $x $false } }; return }
    $ui = Initialize-CerSplitNameUi $m.ExSplitName { $d = $state.MailDlg; if ($null -ne $d) { Update-ExportSplitHint $d } }
    if ($null -ne $ui) { $m.SplitBox = $ui.Box; $m.SplitPrev = $ui.Prev }
    $i = 0
    $mem = $(if ($isMail) { $state.MailSplitMem } else { $state.ExportSplitMem })
    if ($null -ne $mem) { $i = [array]::IndexOf([string[]]@($m.ExSplit.Items), [string]$mem[$m.Title]); if ($i -lt 0) { $i = 0 } }
    $m.ExSplit.SelectedIndex = $i
    $m.ExSplit.Add_SelectionChanged({ Update-ExportSplitHint $state.MailDlg })
    Update-ExportSplitHint $m
}
function Get-ExportSplitKey($m) {
    if ($null -eq $m.ExSplit -or $null -eq $m.SplitKeys -or $m.ExSplit.SelectedIndex -lt 1) { return $null }
    return $m.SplitKeys[$m.ExSplit.SelectedIndex]
}
# grupe za izabranu podjelu (kes po izboru - pravilo se mijenja dok se kuca)
function Get-ExportSplitGroups($m) {
    $k = Get-ExportSplitKey $m
    if ($null -eq $k) { return $null }
    if ($m.SplitGsIdx -ne $m.ExSplit.SelectedIndex -or $null -eq $m.SplitGs) {
        $m.SplitGs = Get-CerSplitGroups $m.Data.Rows $k $m.Data.Klas
        $m.SplitGsIdx = $m.ExSplit.SelectedIndex
    }
    return , $m.SplitGs
}
function Get-ExportSplitCtx($m, $key) {
    $db = $(if ($null -ne $m.Conn -and $m.Conn.Database) { [string]$m.Conn.Database } else { $sDb.Text.Trim() })
    return @{ Title = [string]$m.Title; Col = $(if ($null -ne $key) { [string]$key.Text } else { '' }); Db = $db; When = (Get-Date) }
}
function Update-ExportSplitHint($m) {
    if ($null -eq $m) { return }
    $k = Get-ExportSplitKey $m
    $isMail = ($null -ne $m.MlSend)
    if ($null -eq $k) {
        Show-Visible $m.ExSplitHint $false
        if ($null -ne $m.ExSplitName) { Show-Visible $m.ExSplitName $false }
        if ($isMail) { Update-MailSplitFileUi $m 0 } else { $m.ExOk.Content = 'Izvezi u Excel...' }
        return
    }
    $gs = Get-ExportSplitGroups $m
    $m.ExSplitHint.Text = Get-CerSplitHint $gs
    Show-Visible $m.ExSplitHint $true
    if ($null -ne $m.ExSplitName) {
        Show-Visible $m.ExSplitName $true
        if ($null -ne $m.SplitPrev) { $m.SplitPrev.Text = Get-CerSplitPreview $m.SplitBox.Text (Get-ExportSplitCtx $m $k) $gs 'xlsx' }
    }
    if ($isMail) { Update-MailSplitFileUi $m @($gs).Count } else { $m.ExOk.Content = 'Izvezi u ' + (Get-CerFilesWord @($gs).Count) + '...' }
}
# Excel fajlovi po grupama (Izvoz u Excel i prilozi mejla, 3.46.0): isti izgled tabele (grupe, UKUPNO, analitika...) u
# svakom fajlu, samo redovi te vrijednosti. Slike se ucitaju jednom. Vraca @{ Done; Errs; Stopped }
function Write-CerXlsxSplit($owner, $data, $o, $m, $key, $groups, [string[]]$paths, [string]$title, $conn, [string]$verb = 'Izvozim u Excel') {
    $res = @{ Done = 0; Errs = (New-Object System.Collections.ArrayList); Stopped = $false }
    $pics = $null
    if ($null -ne $data.Pics) {
        $px = Get-ExportPicPx $m
        Save-APicPx $px
        if ($px -gt 0) {
            if (-not (Initialize-APicFiles $owner $conn ([string[]]$data.Pics.List))) { $res.Stopped = $true; return $res }
            $pics = @{ Px = $px; Files = (Get-APicFilesMap ([string[]]$data.Pics.List)) }
        } else { $rp = Remove-GridPicCols $data $o; $data = $rp.Data; $o = $rp.O }
    }
    $extra = $null
    if ($null -ne $o -and @('brend', 'dob', 'obj', 'klas1') -contains $o.G.Kind) { $extra = Get-MailExtraData $m $o.G.Kind }
    $kinds = $data.Kinds; if ($null -eq $kinds) { $kinds = $m.Kinds }
    $when = (Get-Date).ToString('dd.MM.yyyy. HH:mm')
    $n = @($groups).Count
    for ($gi = 0; $gi -lt $n; $gi++) {
        $g = $groups[$gi]
        $ex2 = $extra
        if ($null -ne $extra -and $null -ne $extra.PerRow) { $ex2 = @{ PerRow = (Select-CerStrings $extra.PerRow $g.Idx); Table = $extra.Table } }
        $a = @{ Path = $paths[$gi]; Sheet = [string]$title; Title = "$title - $($g.Name)"; Sub = "$($key.Text): $($g.Name)  ·  tabela iz Cer IT-a, $when"
                Heads = [string[]]$data.Heads; Rows = (Select-CerRows $data.Rows $g.Idx); Kinds = [string[]]$kinds; O = $o
                Idents = (Select-CerStrings $data.Idents $g.Idx); Extra = $ex2; Pics = $pics }
        try {
            $out = Invoke-CerBackground $owner $MailBgWorker @((Get-XlsxBgDefs), (Get-XlsxBgVars), $a) "$verb $($gi + 1) / $($n):  $($g.Name)" -Cancelable
            $r = $null
            if ($null -ne $out -and $out.Count -gt 0) { $r = $out[0] }
            if ($null -eq $r) { throw 'fajl nije napravljen.' }
            if (-not $r.Ok) { throw [string]$r.Error }
            $res.Done++
        }
        catch {
            if ($_.Exception.Message -eq 'Prekinuto.') { $res.Stopped = $true; break }
            [void]$res.Errs.Add("$($g.Name): $($_.Exception.Message)")
        }
    }
    return $res
}
# Excel u vise fajlova: folder (nazivi po pravilu iz prozora Izvoz u Excel)
function Invoke-ExportGridSplit($data, $ex, [string]$title, $statusTb, $owner, $conn, [string]$db) {
    $key = $ex.Split
    $groups = Get-CerSplitGroups $data.Rows $key $data.Klas
    $rule = $(if ($ex.Rule) { $ex.Rule } else { Get-CerSplitRule })
    $names = Get-CerSplitNames $rule @{ Title = $title; Col = [string]$key.Text; Db = $db; When = (Get-Date) } $groups
    $dir = Select-CerFolder $owner ("Izvoz u Excel: folder za $(Get-CerFilesWord @($groups).Count) (po: $($key.Text)). Nazivi: $rule") $state.ExportDir
    if (-not $dir) { return }
    $paths = [string[]]@($names | ForEach-Object { Join-Path $dir ($_ + '.xlsx') })
    if (-not (Confirm-CerSplitOverwrite $owner $paths)) { return }
    $res = @{ Done = 0; Errs = (New-Object System.Collections.ArrayList); Stopped = $false }
    Set-Busy $owner $true
    try { $res = Write-CerXlsxSplit $owner $data $ex.O $ex.M $key $groups $paths $title $conn }
    catch { [void]$res.Errs.Add($_.Exception.Message) }
    finally { Set-Busy $owner $false }
    $state.ExportDir = $dir
    $msg = "Izvezeno u Excel: $($res.Done) od $(Get-CerFilesWord @($groups).Count) (po: $($key.Text)), folder: $dir" + $(if ($res.Stopped) { '  (prekinuto)' } else { '' })
    if ($res.Errs.Count -gt 0) { Set-Msg $statusTb ("$msg.  Greške ($($res.Errs.Count)): " + ((@($res.Errs | Select-Object -First 3)) -join ' | ') + '  Ako je neki fajl otvoren u Excelu, zatvori ga.') 'err' }
    else { Set-Msg $statusTb $msg $(if ($res.Done -gt 0) { 'ok' } else { 'muted' }) }
    if ($res.Done -gt 0) { try { Start-Process -FilePath $dir } catch { } }
}
# Opis izabranog izgleda za poruku poslije izvoza
function Get-MailLayoutText($o) {
    if ($null -eq $o) { return 'obična tabela' }
    $p = @()
    if ($o.Layout -eq 'GRUPE') { $p += "grupe po koloni $($o.G.Text)" } elseif ($o.Layout -eq 'KARTICE') { $p += "kartice po koloni $($o.G.Text)" } else { $p += 'obična tabela' }
    if ($o.Ukupno) { $p += 'UKUPNO' }
    if ($o.Sumarno) { $p += 'sumarna tabela' }
    if ($o.Analitika) { $p += 'analitika' }
    return ($p -join ', ')
}

function Invoke-ExportGrid($grid, [string]$title, $statusTb, $owner, $conn) {
    $view = $grid.ItemsSource
    if ($null -eq $view -or $view -isnot [System.Data.DataView] -or $view.Count -eq 0) {
        Set-Msg $statusTb 'Nema podataka za izvoz: tabela je prazna ili nije učitana (Osvježi).' 'err'
        return
    }
    # 3.30.0: tabela se cita brzo (Get-GridExport), a Excel se pravi u pozadini - prozor ne koci ni kod velikih tabela
    Set-Busy $owner $true
    try { $data = Get-GridExport $grid } finally { Set-Busy $owner $false }
    if ($null -eq $data) { Set-Msg $statusTb 'Nema kolona za izvoz.' 'err'; return }
    # izgled tabele (3.32.0): obicna, grupe, kartice, UKUPNO, sumarna tabela, analitika - kao Posalji na e-mail
    $ex = Show-ExportOptions $data $title $owner $conn
    if ($null -eq $ex) { return }

    $db = if ($conn -and $conn.Database) { $conn.Database } else { $sDb.Text.Trim() }
    if ($null -ne $ex.Split) { Invoke-ExportGridSplit $data $ex $title $statusTb $owner $conn $db; return }      # 3.45.0: vise fajlova
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Title      = 'Izvoz u Excel'
    $dlg.Filter     = 'Excel radna sveska (*.xlsx)|*.xlsx'
    $dlg.DefaultExt = '.xlsx'
    $dlg.AddExtension = $true
    $dlg.FileName   = ((('{0} {1} {2:yyyy-MM-dd HHmm}' -f $title, $db, (Get-Date)) -replace '[\\/:\*\?"<>\|]', '_').Trim()) + '.xlsx'
    $dir = $state.ExportDir
    if (-not $dir -or -not (Test-Path -LiteralPath $dir -PathType Container)) { $dir = [Environment]::GetFolderPath('MyDocuments') }
    $dlg.InitialDirectory = $dir
    if ($dlg.ShowDialog($owner) -ne $true) { return }

    Set-Busy $owner $true
    try {
        $o = $ex.O
        # slike artikala (3.37.0): izabrana velicina - slike koje nisu u kesu se ucitaju (Prekini), ili tabela bez kolone Slika
        $pics = $null; $nPic = 0
        if ($null -ne $data.Pics) {
            $px = Get-ExportPicPx $ex.M
            if ($px -gt 0) {
                if (-not (Initialize-APicFiles $owner $conn ([string[]]$data.Pics.List))) { Set-Msg $statusTb 'Izvoz je prekinut (slike).' 'muted'; return }
                $pics = @{ Px = $px; Files = (Get-APicFilesMap ([string[]]$data.Pics.List)) }
                $nPic = $pics.Files.Count
            } else { $rp = Remove-GridPicCols $data $o; $data = $rp.Data; $o = $rp.O }
        }
        $extra = $null
        if ($null -ne $o -and @('brend', 'dob', 'obj', 'klas1') -contains $o.G.Kind) { $extra = Get-MailExtraData $ex.M $o.G.Kind }      # Brend / dobavljac / zaliha po objektu iz baze
        $kinds = $data.Kinds; if ($null -eq $kinds) { $kinds = $ex.M.Kinds }
        $a = @{ Path = $dlg.FileName; Sheet = [string]$title; Title = [string]$title; Sub = "Tabela iz Cer IT-a, $((Get-Date).ToString('dd.MM.yyyy. HH:mm'))"
                Heads = [string[]]$data.Heads; Rows = $data.Rows; Kinds = [string[]]$kinds; O = $o; Idents = $data.Idents; Extra = $extra; Pics = $pics }
        $out = Invoke-CerBackground $owner $MailBgWorker @((Get-XlsxBgDefs), (Get-XlsxBgVars), $a) 'Izvozim u Excel...'
        $r = $null
        if ($null -ne $out -and $out.Count -gt 0) { $r = $out[0] }
        if ($null -eq $r) { throw 'fajl nije napravljen.' }
        if (-not $r.Ok) { throw [string]$r.Error }
        $state.ExportDir = Split-Path -Parent $dlg.FileName
        Set-Msg $statusTb "Izvezeno u Excel: $($dlg.FileName)   ($($data.Rows.Count) redova, $($data.NCols) kolona; $(Get-MailLayoutText $o)$(if ($nPic -gt 0) { "; $nPic slika, $($pics.Px) px" }))" 'ok'
    }
    catch {
        $m = $_.Exception.Message
        if ($_.Exception -is [System.IO.IOException] -or $m -match 'used by another process|koristi drugi proces|being used') { $m += '  Ako je fajl otvoren u Excelu, zatvori ga i pokušaj ponovo.' }
        Set-Msg $statusTb ('Izvoz nije uspio: ' + $m) 'err'
    }
    finally {
        Set-Busy $owner $false
    }
}

# ---------- Escape za LIKE u DataView.RowFilter ----------
# Znakovi [ ] * % idu u uglaste zagrade (u jednom prolazu), a ' se udvostrucuje.
function ConvertTo-LikeLiteral([string]$text) {
    return ($text -replace '[\[\]\*%]', '[$0]').Replace("'", "''")
}

# Uslov za DataView.RowFilter za jednu kolonu. Bez % = "sadrzi". Sa %: "abc%" = pocinje sa, "%abc" = zavrsava se sa,
# "a%b" = pocinje sa a i zavrsava se sa b (RowFilter dozvoljava dzoker samo na pocetku / kraju, pa se obrazac dijeli).
function Get-RowLike([string]$col, [string]$text) {
    $t = $text.Trim()
    if (-not $t.Contains('%')) { return "$col LIKE '%$(ConvertTo-LikeLiteral $t)%'" }
    $parts = $t -split '%'
    $conds = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $parts.Count; $i++) {
        $p = $parts[$i]
        if (-not $p) { continue }
        $e = ConvertTo-LikeLiteral $p
        if ($i -eq 0)                     { [void]$conds.Add("$col LIKE '$e*'") }
        elseif ($i -eq $parts.Count - 1)  { [void]$conds.Add("$col LIKE '*$e'") }
        else                              { [void]$conds.Add("$col LIKE '*$e*'") }
    }
    if ($conds.Count -eq 0) { return '(1 = 1)' }
    return '(' + ($conds -join ' AND ') + ')'
}
# Isto za vise kolona (bilo koja odgovara)
function Get-RowLikeAny($cols, [string]$text) {
    return '(' + ((@($cols) | ForEach-Object { Get-RowLike $_ $text }) -join ' OR ') + ')'
}

# ---------- Citljivo vrijeme ----------
function Format-Idle($min) {        # 1500 -> "1 d 1 h", 135 -> "2 h 15 min"
    $min = [long]$min
    if ($min -lt 1) { return '< 1 min' }
    $d = [long][Math]::Floor($min / 1440)
    $h = [long][Math]::Floor(($min % 1440) / 60)
    $m = $min % 60
    if ($d -gt 0) { return "$d d $h h" }
    if ($h -gt 0) { return "$h h $m min" }
    return "$m min"
}

function Format-Ago($min) {         # 0 -> "sada", 135 -> "prije 2 h 15 min"
    if ([long]$min -lt 1) { return 'sada' }
    return "prije $(Format-Idle $min)"
}

# ---------- SQL (netonly impersonacija) ----------
function Use-Sql([scriptblock]$Action, $Conn = $null) {
    $c = if ($Conn) { $Conn } else { $state.Conn }
    $imp = $null
    try {
        # NEW_CREDENTIALS impersonacija = isto sto i runas /netonly; 3.47.0: SQL prijava (korisnik + lozinka) bez impersonacije
        $auth = Get-CerAuth
        if (-not $auth.Sql) { $imp = [NetCredContext]::Create($auth.Name, $auth.Domain, $c.Pass) }

        # Napomena: u PowerShell-u se SqlConnectionStringBuilder postavlja preko
        # pravih naziva kljuceva (indexer), a ne preko svojstava (DataSource i sl.).
        $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
        $b['Data Source']             = $c.Server
        $b['Initial Catalog']         = $c.Database
        $b['Application Name']        = 'CerIT'
        $b['Pooling']                 = $false
        $b['Connect Timeout']         = 10
        $b['Encrypt']                 = [bool]$SqlEncrypt
        $b['TrustServerCertificate']  = $true
        if ($auth.Sql) { $b['Integrated Security'] = $false; $b['User ID'] = [string]$auth.User; $b['Password'] = [string]$c.Pass } else { $b['Integrated Security'] = $true }   # 3.47.0

        $conn = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
        try {
            $conn.Open()
            Set-CerSessionUser $conn $auth                                      # 3.49.0: povezani korisnik Pantheona
            & $Action $conn
        }
        finally { $conn.Dispose() }
    }
    finally {
        if ($imp) { $imp.Dispose() }
    }
}

# ---------- padajuci meniji (Opcije ⋯, Izvoz, desni klik na red) - zajednicko za cijelu aplikaciju ----------
# Meni je Popup unutar prozora (ne ContextMenu): tako vaze boje i stilovi teme iz resursa prozora.
# Stavke se dodaju u StackPanel u Popup-u; klik zatvara meni pa izvrsava radnju.
function Add-CerMenuHeader($panel, [string]$text) {
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = $text.ToUpper(); $t.FontSize = 10.5; $t.FontWeight = 'SemiBold'
    $t.Margin = New-Object System.Windows.Thickness(12, $(if ($panel.Children.Count) { 10 } else { 6 }), 12, 4)
    $t.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    [void]$panel.Children.Add($t)
}
function Add-CerMenuSep($panel) {
    $b = New-Object System.Windows.Controls.Border
    $b.Height = 1; $b.Margin = New-Object System.Windows.Thickness(8, 5, 8, 5)
    $b.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardStrokeBrush')
    [void]$panel.Children.Add($b)
}
# Stavka menija (3.34.0, kao meni na macOS-u): samo naziv i precica desno; opis je oblacic (ToolTip), ikona se ne prikazuje
# (ostaje u stavci jer je neki moduli mijenjaju: Content.Children[0] = ikona, Children[1].Children[0] = naziv). Vraca dugme.
function Add-CerMenuItem($win, $pop, $panel, [string]$glyph, [string]$title, [string]$desc, [string]$keys, [scriptblock]$action) {
    $b = New-Object System.Windows.Controls.Button
    $b.Style = $win.FindResource('MenuRow')
    $g = New-Object System.Windows.Controls.Grid
    $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = New-Object System.Windows.GridLength(0)
    $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = New-Object System.Windows.GridLength(1, 'Star')
    $c2 = New-Object System.Windows.Controls.ColumnDefinition; $c2.Width = [System.Windows.GridLength]::Auto
    [void]$g.ColumnDefinitions.Add($c0); [void]$g.ColumnDefinitions.Add($c1); [void]$g.ColumnDefinitions.Add($c2)
    $ic = New-Object System.Windows.Controls.TextBlock
    $ic.FontFamily = $win.FindResource('IconFont'); $ic.Text = $glyph; $ic.Visibility = [System.Windows.Visibility]::Collapsed
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.VerticalAlignment = 'Center'
    $tt = New-Object System.Windows.Controls.TextBlock; $tt.Text = $title
    [void]$sp.Children.Add($tt)
    [System.Windows.Controls.Grid]::SetColumn($sp, 1)
    [void]$g.Children.Add($ic); [void]$g.Children.Add($sp)
    if ($keys) {
        $kt = New-Object System.Windows.Controls.TextBlock; $kt.Text = $keys; $kt.VerticalAlignment = 'Center'
        $kt.Margin = New-Object System.Windows.Thickness(28, 0, 0, 0)
        $kt.Opacity = 0.55
        [System.Windows.Controls.Grid]::SetColumn($kt, 2); [void]$g.Children.Add($kt)
    }
    $b.Content = $g
    if ($desc) { $b.ToolTip = $desc }
    $b.Tag = @{ Pop = $pop; Act = $action; Desc = $desc }
    $b.Add_Click({ param($s, $e) $t = $s.Tag; $t.Pop.IsOpen = $false; & $t.Act })
    [void]$panel.Children.Add($b)
    return $b
}
function Get-CerMenuButtons($pop) { return @($pop.Child.Child.Children | Where-Object { $_ -is [System.Windows.Controls.Button] -and $_.IsEnabled }) }
# Otvaranje / zatvaranje i tastatura: strelice gore / dolje, Enter, Esc. $btn: dugme koje otvara meni (Opcije) ili $null (desni klik).
function Initialize-CerMenu($pop, $btn) {
    $pop.Tag = @{ Closed = [datetime]::MinValue; Btn = $btn; Prep = $null }
    if ($null -ne $btn) {
        $btn.Tag = $pop
        # klik na dugme dok je meni otvoren ga samo zatvara (Popup se vec zatvorio na pritisak misa)
        $btn.Add_Click({ param($s, $e) $p = $s.Tag; if (([datetime]::Now - $p.Tag.Closed).TotalMilliseconds -gt 300) { $p.IsOpen = $true } })
    }
    $pop.Add_Closed({ param($s, $e) $s.Tag.Closed = [datetime]::Now })
    $pop.Add_Opened({
        param($s, $e)
        # fokus na okvir menija (ne na prvu stavku): nista nije oznaceno dok mis ne dodje na stavku ili se ne pritisne strelica
        $bd = $s.Child
        if ($bd -is [System.Windows.FrameworkElement]) { $bd.Focusable = $true; $bd.FocusVisualStyle = $null; [void]$bd.Focus() }
        else { $f = @(Get-CerMenuButtons $s); if ($f.Count) { [void]$f[0].Focus() } }
    })
    $pop.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'Escape') { $e.Handled = $true; $s.IsOpen = $false; if ($s.Tag.Btn) { [void]$s.Tag.Btn.Focus() }; return }
        if ($e.Key -eq 'Down' -or $e.Key -eq 'Up') {
            $e.Handled = $true
            $bs = @(Get-CerMenuButtons $s)
            if ($bs.Count -eq 0) { return }
            $i = -1
            for ($j = 0; $j -lt $bs.Count; $j++) { if ($bs[$j].IsKeyboardFocused) { $i = $j } }
            $i = $(if ($e.Key -eq 'Down') { ($i + 1) % $bs.Count } elseif ($i -lt 0) { $bs.Count - 1 } else { ($i - 1 + $bs.Count) % $bs.Count })
            [void]$bs[$i].Focus()
        }
    })
}
# Desni klik na red tabele: red se oznaci (ako vec nije medju oznacenima) i meni se otvori kod misa.
# Taster Meni ili Shift+F10: meni kod oznacenog reda. $prep: prije otvaranja (npr. ukljuci / iskljuci stavke).
function Initialize-CerGridMenu($grid, $pop, [scriptblock]$prep) {
    Initialize-CerMenu $pop $null
    $pop.Tag.Prep = $prep
    $grid.Tag = $pop
    $state.Ctx.Own[(Get-CerId $grid)] = $true                 # 3.40.0: zajednicke radnje (kopiranje, oznake, izvoz) na dnu menija
    $grid.Add_PreviewMouseRightButtonDown({
        param($s, $e)
        $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
        if ($null -eq $row) { return }
        if (-not $row.IsSelected) { $s.SelectedItems.Clear(); $row.IsSelected = $true }
        $s.CurrentItem = $row.Item
    })
    $grid.Add_PreviewMouseRightButtonUp({
        param($s, $e)
        $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
        if ($null -eq $row) { return }
        $p = $s.Tag
        $p.PlacementTarget = $null; $p.Placement = 'MousePoint'; $p.HorizontalOffset = 0; $p.VerticalOffset = 0
        if ($p.Tag.Prep) { & $p.Tag.Prep }
        try { Update-CerCtxOwn $s $p $row (Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridCell])) } catch { Write-CerCtxError 'meni tabele' $_ }
        $p.IsOpen = $true
        $e.Handled = $true
    })
    $grid.Add_PreviewKeyDown({
        param($s, $e)
        $k = $(if ($e.Key -eq 'System') { $e.SystemKey } else { $e.Key })
        $shift = [System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift
        if (-not ($k -eq 'Apps' -or ($k -eq 'F10' -and $shift)) -or $null -eq $s.SelectedItem) { return }
        $e.Handled = $true
        $p = $s.Tag
        $row = $s.ItemContainerGenerator.ContainerFromItem($s.SelectedItem)
        if ($null -ne $row) { $p.PlacementTarget = $row; $p.Placement = 'Bottom'; $p.HorizontalOffset = 60; $p.VerticalOffset = 0 }
        else { $p.PlacementTarget = $s; $p.Placement = 'Center'; $p.HorizontalOffset = 0; $p.VerticalOffset = 0 }
        if ($p.Tag.Prep) { & $p.Tag.Prep }
        try { Update-CerCtxOwn $s $p $row $null } catch { Write-CerCtxError 'meni tabele' $_ }
        $p.IsOpen = $true
    })
}
function Set-CerMenuItemState($b, [bool]$on, [string]$whyNot) {
    $b.IsEnabled = $on
    $d = $(if ($b.Tag -is [hashtable]) { [string]$b.Tag.Desc } else { '' })
    $b.ToolTip = $(if (-not $on -and $whyNot) { $whyNot } elseif ($d) { $d } else { $null })
}

# ---------- desni klik kroz cijelu aplikaciju (3.40.0) ----------
# Svaki prozor (Add-Chrome -> Register-CerCtxWindow): desni klik (i taster Meni / Shift+F10)
#   - na red tabele: radnje modula (Register-CerGridCtx) + zajednicke radnje: kopiranje (celija, redovi, sa zaglavljem, kolona),
#     oznake (kvacice), kolone, izvoz u Excel / PDF, slanje na e-mail, osvjezavanje (3.43.0: bez sortiranja - klik na zaglavlje);
#   - u polje za tekst: Ponisti, Ponovi, Iseci, Kopiraj, Zalijepi, Obrisi, Oznaci sve (umjesto sivog menija Windowsa).
# Tabele sa svojim menijem (Initialize-CerGridMenu: Problemi, Kontakti, Izvjestaji) dobiju zajednicke radnje na dnu menija.
$state.Ctx = @{ Grids = @{}; Own = @{}; Pops = @{}; Exp = @{}; ExpWin = @{}; Cur = $null; Tb = $null; EatUp = $false; Pend = $null }
function Get-CerId($o) { return [System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($o) }
# $def: Items (radnje modula), Count (poslije promjene kvacica), Only (oznaci samo taj red, kao klik), ExportBtn, MailBtn, RefreshBtn,
#       Copy = 'Tabela' (3.43.0): od zajednickog kopiranja samo Kopiraj cijelu tabelu (ostalo kopiranje je u radnjama modula)
# Stavka: '-' = razdjelnik; @{ T = naziv ili { param($c) naziv }; K = precica; Run = { param($c) ... }; Show = { param($c) bool };
#         On = { param($c) bool } } ili @{ Btn = dugme; T = naziv (inace tekst dugmeta) } - klik na dugme prozora.
function Register-CerGridCtx($grid, [hashtable]$def) {
    if ($null -eq $grid) { return }
    $def.Grid = $grid
    $state.Ctx.Grids[(Get-CerId $grid)] = $def
}
function Get-CerGridCtxDef($grid) {
    $d = $state.Ctx.Grids[(Get-CerId $grid)]
    if ($null -ne $d -and [object]::ReferenceEquals($d.Grid, $grid)) { return $d }
    return $null
}
function Get-CerRootPanel($win) {
    $x = $win.Content
    for ($i = 0; $i -lt 8 -and $null -ne $x; $i++) {
        if ($x -is [System.Windows.Controls.Panel]) { return $x }
        if ($x -is [System.Windows.Controls.Decorator]) { $x = $x.Child }
        elseif ($x -is [System.Windows.Controls.ContentControl]) { $x = $x.Content }
        else { break }
    }
    return $null
}
# jedan meni po prozoru (Popup u korijenu prozora - boje teme vaze), stavke se slazu pri svakom otvaranju
function Get-CerCtxPop($win, $el = $null) {
    $id = Get-CerId $win
    $m = $state.Ctx.Pops[$id]
    if ($null -ne $m -and [object]::ReferenceEquals($m.Win, $win) -and $null -ne $m.Pop.Parent) { return $m }
    $hp = Get-CerRootPanel $win
    if ($null -eq $hp -and $null -ne $el) { $hp = Get-CerHostPanel $el }
    if ($null -eq $hp) { throw 'meni: prozor nema panel za meni' }
    $pop = New-Object System.Windows.Controls.Primitives.Popup
    $pop.StaysOpen = $false; $pop.AllowsTransparency = $true; $pop.PopupAnimation = 'None'; $pop.Placement = 'MousePoint'
    $bd = New-Object System.Windows.Controls.Border
    $bd.Margin = New-Object System.Windows.Thickness(0, 0, 16, 16); $bd.Padding = New-Object System.Windows.Thickness(5)
    $bd.MinWidth = 230; $bd.CornerRadius = New-Object System.Windows.CornerRadius(8); $bd.BorderThickness = New-Object System.Windows.Thickness(1)
    $bd.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardBrush')
    $bd.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $fx = New-Object System.Windows.Media.Effects.DropShadowEffect
    $fx.BlurRadius = 16; $fx.ShadowDepth = 4; $fx.Direction = 270; $fx.Opacity = 0.22
    $bd.Effect = $fx
    $sp = New-Object System.Windows.Controls.StackPanel
    $bd.Child = $sp; $pop.Child = $bd
    # na pocetak (bez velicine): u DockPanel-u zadnji element popunjava prostor
    if ($hp -is [System.Windows.Controls.DockPanel]) { [System.Windows.Controls.DockPanel]::SetDock($pop, [System.Windows.Controls.Dock]::Top) }
    $hp.Children.Insert(0, $pop)
    Initialize-CerMenu $pop $null
    $m = @{ Win = $win; Pop = $pop; Panel = $sp }
    $state.Ctx.Pops[$id] = $m
    return $m
}
function Open-CerCtxPop($pop, $target, [bool]$kbd) {
    if ($kbd -and $null -ne $target) { $pop.PlacementTarget = $target; $pop.Placement = 'Bottom'; $pop.HorizontalOffset = 40; $pop.VerticalOffset = 0 }
    else { $pop.PlacementTarget = $null; $pop.Placement = 'MousePoint'; $pop.HorizontalOffset = 0; $pop.VerticalOffset = 0 }
    $pop.IsOpen = $true
}
# stavka menija: radnja ($run param($c, $arg)) se izvrsi kad se meni zatvori (dijalozi se otvaraju poslije klika)
function Add-CerCtxItem($win, $pop, $panel, [string]$title, [string]$keys, [scriptblock]$run, $arg = $null, [string]$desc = '') {
    $b = Add-CerMenuItem $win $pop $panel '' $title $desc $keys {}
    $b.Tag.Run = $run; $b.Tag.Arg = $arg; $b.Tag.Win = $win
    $b.Add_Click({
        param($s, $e)
        $t = $s.Tag
        $state.Ctx.Pend = @{ Run = $t.Run; Arg = $t.Arg; C = $state.Ctx.Cur }
        Invoke-Later $t.Win {
            $p = $state.Ctx.Pend; $state.Ctx.Pend = $null
            if ($null -ne $p) { try { & $p.Run $p.C $p.Arg } catch { Show-Toast ('Radnja nije uspjela: ' + $_.Exception.Message) 'err' } }
        }
    })
    return $b
}
function Add-CerCtxSep($panel) {
    $n = $panel.Children.Count
    if ($n -eq 0) { return }
    $last = $panel.Children[$n - 1]
    if ($last -is [System.Windows.Controls.Border] -and $last.Height -eq 1) { return }
    Add-CerMenuSep $panel
}
function Remove-CerCtxTrailingSep($panel) {
    while ($panel.Children.Count -gt 0) {
        $last = $panel.Children[$panel.Children.Count - 1]
        if ($last -is [System.Windows.Controls.Border] -and $last.Height -eq 1) { $panel.Children.RemoveAt($panel.Children.Count - 1) } else { break }
    }
}
function Invoke-CerCtxBtn($b) {
    if ($null -ne $b -and $b.IsEnabled) { $b.RaiseEvent((New-Object System.Windows.RoutedEventArgs([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, $b))) }
}
function Get-CerBtnText($b) {
    $x = $b.Content
    if ($x -is [string]) { return $x }
    if ($x -is [System.Windows.Controls.Panel]) { foreach ($ch in $x.Children) { if ($ch -is [System.Windows.Controls.TextBlock] -and $ch.FontFamily.Source -notmatch 'Icons|MDL2') { return $ch.Text } } }
    if ($x -is [System.Windows.Controls.TextBlock]) { return $x.Text }
    return ''
}
function Set-CerClipboard([string]$text, [string]$what) {
    if (-not $text) { Show-Toast 'Nema teksta za kopiranje.' 'warn'; return }
    for ($i = 0; $i -lt 4; $i++) {
        try { [System.Windows.Clipboard]::SetText($text); Show-Toast "Kopirano: $what" 'ok'; return } catch { Start-Sleep -Milliseconds 60 }
    }
    Show-Toast 'Kopiranje nije uspjelo (clipboard je zauzet).' 'err'
}

# --- tabela: kolone, vrijednosti, redovi ---
function Get-CerCtxCols($grid) {
    $out = New-Object System.Collections.ArrayList
    $tbl = $null                                                  # ne $( ): DataTable bi se razvio u niz redova
    if ($grid.ItemsSource -is [System.Data.DataView]) { $tbl = $grid.ItemsSource.Table }
    foreach ($col in @($grid.Columns | Sort-Object DisplayIndex)) {
        if ($col.Visibility -ne [System.Windows.Visibility]::Visible) { continue }
        $pic = $false
        foreach ($x in $ExportPicCols) { if ([object]::ReferenceEquals($x, $col)) { $pic = $true } }
        if ($pic) { continue }
        $pth = $null; $fmt = $null
        foreach ($x in $ExportExtra) { if ([object]::ReferenceEquals($x.Col, $col)) { $pth = $x.Path } }
        if (-not $pth -and $col -is [System.Windows.Controls.DataGridBoundColumn] -and $null -ne $col.Binding -and $null -ne $col.Binding.Path) { $pth = [string]$col.Binding.Path.Path; $fmt = $col.Binding.StringFormat }
        if (-not $pth -and $col.SortMemberPath) { $pth = [string]$col.SortMemberPath }
        if (-not $pth -or $pth -eq 'Oznaci' -or $pth.Contains('.') -or $pth.Contains('[')) { continue }
        if ($null -ne $tbl -and -not $tbl.Columns.Contains($pth)) { continue }
        $h = $col.Header
        $hs = $(if ($h -is [string]) { $h } elseif ($h -is [System.Windows.Controls.TextBlock]) { $h.Text } else { $pth })
        [void]$out.Add(@{ Col = $col; Path = $pth; Fmt = $fmt; Head = ([string]$hs).Trim() })
    }
    return , $out
}
function Format-CerCtxVal($item, $cd) {
    $v = $null
    try {
        if ($item -is [System.Data.DataRowView] -or $item -is [System.Data.DataRow]) { $v = $item[$cd.Path] } else { $v = $item.($cd.Path) }
    } catch { return '' }
    if ($null -eq $v -or $v -is [System.DBNull]) { return '' }
    if ($cd.Fmt) {
        try { return $(if ($cd.Fmt.Contains('{')) { [string]::Format($PdfCulture, $cd.Fmt, $v) } else { [string]::Format($PdfCulture, '{0:' + $cd.Fmt + '}', $v) }) } catch { }
    }
    if ($v -is [datetime]) { return $(if ($v.TimeOfDay.Ticks -eq 0) { $v.ToString('dd.MM.yyyy') } else { $v.ToString('dd.MM.yyyy HH:mm') }) }
    if ($v -is [bool]) { return $(if ($v) { 'DA' } else { 'NE' }) }
    if ($v -is [decimal] -or $v -is [double]) { return ([double]$v).ToString($PdfCulture) }
    return ([string]$v).Trim()
}
function Test-CerCtxChk($grid) { return ($grid.ItemsSource -is [System.Data.DataView] -and $grid.ItemsSource.Table.Columns.Contains('Oznaci')) }
# redovi na koje se radnja odnosi: oznaceni kvacicom (tabele sa kvacicama) ili izabrani; redoslijed kao u tabeli
function Get-CerCtxRows($c) {
    $g = $c.Grid
    $out = New-Object System.Collections.ArrayList
    if ($c.Chk) {
        $rs = Get-OChecked $g
        if ($rs.Count -le 1) { foreach ($r in $rs) { [void]$out.Add($r) } }
        else {
            $hs = New-Object 'System.Collections.Generic.HashSet[object]'
            foreach ($r in $rs) { [void]$hs.Add($r) }
            foreach ($drv in $g.ItemsSource) { if ($hs.Contains($drv.Row)) { [void]$out.Add($drv.Row) } }
        }
    } else {
        $sel = @($g.SelectedItems | Where-Object { $_ -ne [System.Windows.Data.CollectionView]::NewItemPlaceholder })
        if ($sel.Count -le 1) { foreach ($x in $sel) { [void]$out.Add($x) } }
        else {
            $hs = New-Object 'System.Collections.Generic.HashSet[object]'
            foreach ($x in $sel) { [void]$hs.Add($x) }
            foreach ($x in $g.Items) { if ($hs.Contains($x)) { [void]$out.Add($x) } }
        }
    }
    if ($out.Count -eq 0 -and $null -ne $c.Item) { [void]$out.Add($c.Item) }
    return , $out
}
# tekst za clipboard (tabulator izmedju kolona - lijepi se u Excel); formatiranje u petlji (bez poziva funkcije po celiji - brzo i za 10.000+ redova)
function Get-CerCtxText($rows, $cols, [bool]$head) {
    $n = @($rows).Count
    $big = ($n -gt 2000)
    if ($big) { [System.Windows.Input.Mouse]::OverrideCursor = [System.Windows.Input.Cursors]::Wait }
    try {
        $cn = $cols.Count
        $paths = New-Object string[] $cn; $fmts = New-Object string[] $cn
        for ($i = 0; $i -lt $cn; $i++) {
            $paths[$i] = [string]$cols[$i].Path
            $f = [string]$cols[$i].Fmt
            $fmts[$i] = $(if (-not $f) { '' } elseif ($f.Contains('{')) { $f } else { '{0:' + $f + '}' })
        }
        $sb = New-Object System.Text.StringBuilder
        if ($head) { [void]$sb.Append((@($cols | ForEach-Object { $_.Head }) -join "`t")).Append("`r`n") }
        $vals = New-Object string[] $cn
        foreach ($r in $rows) {
            $isRow = ($r -is [System.Data.DataRowView] -or $r -is [System.Data.DataRow])
            for ($i = 0; $i -lt $cn; $i++) {
                $v = $null
                if ($isRow) { $v = $r[$paths[$i]] } else { try { $v = $r.($paths[$i]) } catch { $v = $null } }
                if ($null -eq $v -or $v -is [System.DBNull]) { $vals[$i] = ''; continue }
                $t = $null
                if ($fmts[$i]) { try { $t = [string]::Format($PdfCulture, $fmts[$i], $v) } catch { $t = $null } }
                if ($null -eq $t) {
                    if ($v -is [datetime]) { $t = $(if ($v.TimeOfDay.Ticks -eq 0) { $v.ToString('dd.MM.yyyy') } else { $v.ToString('dd.MM.yyyy HH:mm') }) }
                    elseif ($v -is [bool]) { $t = $(if ($v) { 'DA' } else { 'NE' }) }
                    elseif ($v -is [decimal] -or $v -is [double]) { $t = ([double]$v).ToString($PdfCulture) }
                    else { $t = ([string]$v).Trim() }
                }
                if ($t.IndexOfAny([char[]]"`t`r`n") -ge 0) { $t = $t -replace "[`t`r`n]+", ' ' }
                $vals[$i] = $t
            }
            [void]$sb.Append(($vals -join "`t")).Append("`r`n")
        }
        return $sb.ToString().TrimEnd("`r", "`n")
    } finally { if ($big) { [System.Windows.Input.Mouse]::OverrideCursor = $null } }
}
function Get-CerCtxAllRows($grid) {
    $l = New-Object System.Collections.ArrayList
    $ph = [System.Windows.Data.CollectionView]::NewItemPlaceholder
    foreach ($x in $grid.Items) { if ($x -ne $ph) { [void]$l.Add($x) } }
    return , $l
}
function Get-CerCtxN($c) {
    if ($c.Chk) { $n = Get-OCheckedCount $c.Grid } else { $n = @($c.Grid.SelectedItems).Count }
    if ($n -eq 0 -and $null -ne $c.Item) { $n = 1 }
    return [int]$n
}
function New-CerCtxInfo($win, $grid, $row, $cell) {
    $item = $(if ($null -ne $row) { $row.Item } else { $null })
    if ($item -eq [System.Windows.Data.CollectionView]::NewItemPlaceholder) { $item = $null }
    $col = $(if ($null -ne $cell) { $cell.Column } else { $null })
    if ($null -eq $col -and $null -ne $item) { $col = $grid.CurrentColumn }
    $cols = Get-CerCtxCols $grid
    $cd = $null
    if ($null -ne $col) { foreach ($x in $cols) { if ([object]::ReferenceEquals($x.Col, $col)) { $cd = $x } } }
    $c = @{ Win = $win; Grid = $grid; Row = $row; Item = $item; Col = $col; ColDef = $cd; Cols = $cols; Chk = (Test-CerCtxChk $grid); N = 0; Def = (Get-CerGridCtxDef $grid) }
    $c.N = Get-CerCtxN $c
    return $c
}
# desni klik na red tabele sa kvacicama: red koji nije oznacen postaje jedini oznaceni (kao lijevi klik)
function Set-CerCtxRowFocus($grid, $row) {
    $item = $row.Item
    if ($null -eq $item -or $item -eq [System.Windows.Data.CollectionView]::NewItemPlaceholder) { return }
    $def = Get-CerGridCtxDef $grid
    if ((Test-CerCtxChk $grid) -and $item -is [System.Data.DataRowView]) {
        if (-not [bool]($item['Oznaci'] -eq $true)) {
            if ($null -ne $def -and $def.Only) { & $def.Only $item }
            else {
                foreach ($r in $item.DataView.Table.Select('Oznaci = true')) { if (-not [object]::ReferenceEquals($r, $item.Row)) { $r['Oznaci'] = $false } }
                $item['Oznaci'] = $true; try { $item.EndEdit() } catch { }
            }
            if ($null -ne $def -and $def.Count) { try { & $def.Count } catch { } }
        }
    }
    if (-not $row.IsSelected -and $grid.SelectionUnit -ne [System.Windows.Controls.DataGridSelectionUnit]::Cell) {
        try { if ($grid.SelectionMode -eq [System.Windows.Controls.DataGridSelectionMode]::Extended) { $grid.SelectedItems.Clear() }; $row.IsSelected = $true } catch { }
    }
}
function Get-CerCtxExport($c) {
    $b = $null
    if ($null -ne $c.Def) { $b = $c.Def.ExportBtn }
    else {
        $l = $state.Ctx.ExpWin[(Get-CerId $c.Win)]
        $mine = @($l | Where-Object { [object]::ReferenceEquals([System.Windows.Window]::GetWindow($_), $c.Win) })
        if ($mine.Count -eq 1) { $b = $mine[0] }
    }
    if ($null -eq $b) { return $null }
    $x = $state.Ctx.Exp[(Get-CerId $b)]
    if ($null -ne $x -and [object]::ReferenceEquals($x.Btn, $b)) { return $x }
    return $null
}
function Add-CerCtxDefItems($win, $pop, $panel, $c) {
    foreach ($it in @($c.Def.Items)) {
        if ($it -is [string]) { if ($it -eq '-') { Add-CerCtxSep $panel }; continue }
        if ($it.Show -and -not (& $it.Show $c)) { continue }
        $t = $(if ($it.T -is [scriptblock]) { [string](& $it.T $c) } else { [string]$it.T })
        if ($it.ContainsKey('Btn')) {
            $btn = $it.Btn
            if ($null -eq $btn -or -not $btn.IsVisible) { continue }
            if (-not $t) { $t = Get-CerBtnText $btn }
            $b = Add-CerCtxItem $win $pop $panel $t ([string]$it.K) { param($c, $a) Invoke-CerCtxBtn $a } $btn
            Set-CerMenuItemState $b $btn.IsEnabled ''
        } else {
            if ($null -eq $it.Run) { continue }
            $b = Add-CerCtxItem $win $pop $panel $t ([string]$it.K) $it.Run $null ([string]$it.D)
            if ($it.On) { Set-CerMenuItemState $b ([bool](& $it.On $c)) '' }
        }
    }
}
# zajednicke radnje tabele (na kraj menija)
function Add-CerCtxGridItems($win, $pop, $panel, $c) {
    $g = $c.Grid
    # kopiranje; Copy = 'Tabela' (3.43.0): samo cijela tabela, odmah ispod kopiranja iz radnji modula (Kopiraj ident, naziv)
    $only = ($null -ne $c.Def -and [string]$c.Def.Copy -eq 'Tabela')
    if (-not $only) { Add-CerCtxSep $panel }
    if ($null -ne $c.Item -and -not $only) {
        if ($null -ne $c.ColDef) {
            $val = Format-CerCtxVal $c.Item $c.ColDef
            $pv = $(if ($val.Length -gt 28) { $val.Substring(0, 27) + '…' } else { $val })
            $b = Add-CerCtxItem $win $pop $panel ('Kopiraj „' + $c.ColDef.Head + '“' + $(if ($pv) { ': ' + $pv } else { '' })) '' { param($c, $a) Set-CerClipboard $a 'vrijednost ćelije' } $val
            Set-CerMenuItemState $b ([bool]$val) ''
        }
        if ($c.Cols.Count -gt 0) {
            $lbl = $(if ($c.N -gt 1) { "Kopiraj označene redove ($($c.N))" } else { 'Kopiraj red' })
            [void](Add-CerCtxItem $win $pop $panel $lbl '' { param($c, $a) $rs = Get-CerCtxRows $c; Set-CerClipboard (Get-CerCtxText $rs $c.Cols $false) $(if ($rs.Count -eq 1) { '1 red' } else { "$($rs.Count) redova" }) })
            [void](Add-CerCtxItem $win $pop $panel 'Kopiraj sa nazivima kolona' '' { param($c, $a) $rs = Get-CerCtxRows $c; Set-CerClipboard (Get-CerCtxText $rs $c.Cols $true) "$($rs.Count) $(if ($rs.Count -eq 1) { 'red' } else { 'redova' }) sa nazivima kolona" })
        }
    }
    if ($null -ne $c.ColDef -and $g.Items.Count -gt 0 -and -not $only) {
        [void](Add-CerCtxItem $win $pop $panel ('Kopiraj kolonu „' + $c.ColDef.Head + '“') '' {
            param($c, $a)
            $rs = Get-CerCtxAllRows $c.Grid
            Set-CerClipboard (Get-CerCtxText $rs @($c.ColDef) $false) "kolona $($c.ColDef.Head) ($($rs.Count) redova)"
        })
    }
    if ($g.Items.Count -gt 0 -and $c.Cols.Count -gt 0) {
        [void](Add-CerCtxItem $win $pop $panel 'Kopiraj cijelu tabelu' '' {
            param($c, $a)
            $rs = Get-CerCtxAllRows $c.Grid
            Set-CerClipboard (Get-CerCtxText $rs $c.Cols $true) "tabela ($($rs.Count) redova) - zalijepi u Excel"
        })
    }
    # oznake
    Add-CerCtxSep $panel
    if ($c.Chk -and $g.Items.Count -gt 0) {
        [void](Add-CerCtxItem $win $pop $panel 'Označi sve prikazane' '' { param($c, $a) Set-OChecked $c.Grid $true; if ($c.Def -and $c.Def.Count) { & $c.Def.Count } })
        $b = Add-CerCtxItem $win $pop $panel 'Poništi sve oznake' '' { param($c, $a) Set-OChecked $c.Grid $false; if ($c.Def -and $c.Def.Count) { & $c.Def.Count } }
        Set-CerMenuItemState $b ((Get-OCheckedCount $g) -gt 0) ''
        if ($null -ne $c.Item -and $c.Item -is [System.Data.DataRowView]) {
            $on = [bool]($c.Item['Oznaci'] -eq $true)
            [void](Add-CerCtxItem $win $pop $panel $(if ($on) { 'Ukloni oznaku sa ovog reda' } else { 'Dodaj ovaj red u označene' }) 'Ctrl+klik' {
                param($c, $a) $c.Item['Oznaci'] = -not [bool]($c.Item['Oznaci'] -eq $true); try { $c.Item.EndEdit() } catch { }; if ($c.Def -and $c.Def.Count) { & $c.Def.Count }
            })
        }
    } elseif ($g.SelectionMode -eq [System.Windows.Controls.DataGridSelectionMode]::Extended -and $g.Items.Count -gt 1) {
        [void](Add-CerCtxItem $win $pop $panel 'Označi sve redove' 'Ctrl+A' { param($c, $a) $c.Grid.SelectAll(); [void]$c.Grid.Focus() })
    }
    # kolone, izvoz, e-mail, osvjezi
    Add-CerCtxSep $panel
    $cf = Get-CerColFltOf $g                                     # 3.44.0: filteri u zaglavlju kolona
    if ($null -ne $cf -and $cf.Cols.Count -gt 0) {
        $nm = @(foreach ($k in $cf.Cols.Keys) { $cf.Cols[$k].Head }) -join ', '
        [void](Add-CerCtxItem $win $pop $panel ("Ukloni filtere kolona ($($cf.Cols.Count))") '' { param($c, $a) Clear-CerColFilters $c.Grid } $null ('Filteri u zaglavlju: ' + $nm))
    }
    $cc = $state.ColChoosers[(Get-CerId $g)]
    if ($null -ne $cc -and [object]::ReferenceEquals($cc.Grid, $g)) {
        [void](Add-CerCtxItem $win $pop $panel 'Kolone...' '' { param($c, $a) Show-CerColumnChooser $a $null } $cc)
    }
    $ex = Get-CerCtxExport $c
    if ($null -ne $ex -and $g.Items.Count -gt 0) {
        $on = $ex.Btn.IsEnabled
        $b = Add-CerCtxItem $win $pop $panel 'Izvoz u Excel' '' { param($c, $a) & $a.Excel } $ex; Set-CerMenuItemState $b $on ''
        $b = Add-CerCtxItem $win $pop $panel 'Izvoz u PDF' '' { param($c, $a) & $a.Pdf } $ex; Set-CerMenuItemState $b $on ''
    }
    if ($null -ne $c.Def -and $null -ne $c.Def.MailBtn -and $c.Def.MailBtn.IsVisible -and $g.Items.Count -gt 0) {
        $b = Add-CerCtxItem $win $pop $panel 'Pošalji na e-mail...' '' { param($c, $a) Invoke-CerCtxBtn $a } $c.Def.MailBtn
        Set-CerMenuItemState $b $c.Def.MailBtn.IsEnabled ''
    }
    if ($null -ne $c.Def -and $null -ne $c.Def.RefreshBtn -and $c.Def.RefreshBtn.IsVisible) {
        $rt = $(if ($c.Def.RefreshT) { [string]$c.Def.RefreshT } else { 'Osvježi' })
        $b = Add-CerCtxItem $win $pop $panel $rt ([string]$c.Def.RefreshK) { param($c, $a) Invoke-CerCtxBtn $a } $c.Def.RefreshBtn
        Set-CerMenuItemState $b $c.Def.RefreshBtn.IsEnabled ''
    }
    Remove-CerCtxTrailingSep $panel
}
function Show-CerGridCtx($win, $grid, $row, $cell, [bool]$kbd) {
    $m = Get-CerCtxPop $win $grid
    if ($m.Pop.IsOpen) { $m.Pop.IsOpen = $false }
    $p = $m.Panel
    $p.Children.Clear()
    $c = New-CerCtxInfo $win $grid $row $cell
    $state.Ctx.Cur = $c
    # greska u jednom dijelu ne sprecava meni: zapise se u audit log, a otvori se ono sto je slozeno
    if ($null -ne $c.Def -and $c.Def.Items -and $null -ne $c.Item) { try { Add-CerCtxDefItems $win $m.Pop $p $c } catch { Write-CerCtxError 'radnje modula' $_ } }
    try { Add-CerCtxGridItems $win $m.Pop $p $c } catch { Write-CerCtxError 'zajednicke radnje' $_ }
    Remove-CerCtxTrailingSep $p
    if ($p.Children.Count -eq 0) { return $false }
    Open-CerCtxPop $m.Pop $(if ($null -ne $row) { $row } else { $grid }) $kbd
    return $true
}
# tabele sa svojim menijem: zajednicke radnje se dodaju na dno (i uklone pri sljedecem otvaranju)
function Update-CerCtxOwn($grid, $pop, $row, $cell) {
    $panel = $pop.Child.Child
    if ($panel -isnot [System.Windows.Controls.Panel]) { return }
    if ($pop.Tag -is [hashtable] -and $null -ne $pop.Tag.Gen) { foreach ($el in @($pop.Tag.Gen)) { [void]$panel.Children.Remove($el) } }
    $gen = New-Object System.Collections.ArrayList
    $n = $panel.Children.Count
    # 3.40.2: dodate stavke se pamte i kad nesto pukne (inace bi se pri svakom otvaranju dodavale ponovo)
    try {
        $win = [System.Windows.Window]::GetWindow($grid)
        $c = New-CerCtxInfo $win $grid $row $cell
        $state.Ctx.Cur = $c
        Add-CerCtxGridItems $win $pop $panel $c
    } catch { Write-CerCtxError 'zajednicke radnje (meni tabele)' $_ }
    finally {
        Remove-CerCtxTrailingSep $panel
        for ($i = $n; $i -lt $panel.Children.Count; $i++) { [void]$gen.Add($panel.Children[$i]) }
        if ($pop.Tag -is [hashtable]) { $pop.Tag.Gen = $gen }
    }
}

# --- polje za tekst ---
function Show-CerTextCtx($win, $tb, [bool]$kbd) {
    $m = Get-CerCtxPop $win $tb
    if ($m.Pop.IsOpen) { $m.Pop.IsOpen = $false }
    $p = $m.Panel
    $p.Children.Clear()
    $state.Ctx.Tb = $tb
    $state.Ctx.Cur = @{ Tb = $tb }
    $ro = $tb.IsReadOnly
    $sel = ($tb.SelectionLength -gt 0)
    $clip = $false; try { $clip = [System.Windows.Clipboard]::ContainsText() } catch { }
    if (-not $ro) {
        $b = Add-CerCtxItem $win $m.Pop $p 'Poništi' 'Ctrl+Z' { param($c, $a) $t = $c.Tb; [void]$t.Focus(); if ($t.CanUndo) { [void]$t.Undo() } }; Set-CerMenuItemState $b $tb.CanUndo ''
        $b = Add-CerCtxItem $win $m.Pop $p 'Ponovi' 'Ctrl+Y' { param($c, $a) $t = $c.Tb; [void]$t.Focus(); if ($t.CanRedo) { [void]$t.Redo() } }; Set-CerMenuItemState $b $tb.CanRedo ''
        Add-CerMenuSep $p
        $b = Add-CerCtxItem $win $m.Pop $p 'Iseci' 'Ctrl+X' { param($c, $a) $t = $c.Tb; [void]$t.Focus(); $t.Cut() }; Set-CerMenuItemState $b $sel ''
    }
    $b = Add-CerCtxItem $win $m.Pop $p 'Kopiraj' 'Ctrl+C' { param($c, $a) $t = $c.Tb; [void]$t.Focus(); $t.Copy() }; Set-CerMenuItemState $b $sel ''
    if (-not $ro) {
        $b = Add-CerCtxItem $win $m.Pop $p 'Zalijepi' 'Ctrl+V' { param($c, $a) $t = $c.Tb; [void]$t.Focus(); $t.Paste() }; Set-CerMenuItemState $b $clip ''
        $b = Add-CerCtxItem $win $m.Pop $p 'Obriši' 'Del' { param($c, $a) $t = $c.Tb; [void]$t.Focus(); $t.SelectedText = '' }; Set-CerMenuItemState $b $sel ''
    }
    Add-CerMenuSep $p
    $has = [bool]$tb.Text
    $b = Add-CerCtxItem $win $m.Pop $p 'Označi sve' 'Ctrl+A' { param($c, $a) $t = $c.Tb; [void]$t.Focus(); $t.SelectAll() }; Set-CerMenuItemState $b $has ''
    if ($has) {
        $b = Add-CerCtxItem $win $m.Pop $p 'Kopiraj sve' '' { param($c, $a) Set-CerClipboard $c.Tb.Text 'tekst polja' }
        if (-not $ro) { [void](Add-CerCtxItem $win $m.Pop $p 'Isprazni polje' '' { param($c, $a) $t = $c.Tb; [void]$t.Focus(); $t.SelectAll(); $t.SelectedText = '' }) }
    }
    Open-CerCtxPop $m.Pop $tb $kbd
    return $true
}

# --- prozor: desni klik, taster Meni / Shift+F10 ---
function Test-CerCtxSkip($src) {
    foreach ($t in @([System.Windows.Controls.Primitives.ScrollBar], [System.Windows.Controls.Primitives.DataGridColumnHeader], [System.Windows.Controls.PasswordBox], [System.Windows.Controls.Primitives.Popup])) {
        if ($null -ne (Get-Ancestor $src $t)) { return $true }
    }
    return $false
}
function Invoke-CerCtxDown($win, $e) {
    $src = $e.OriginalSource
    $row = Get-Ancestor $src ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row) { return }
    $grid = Get-Ancestor $row ([System.Windows.Controls.DataGrid])
    if ($null -eq $grid -or $state.Ctx.Own.ContainsKey((Get-CerId $grid))) { return }
    $tb = Get-Ancestor $src ([System.Windows.Controls.TextBox])
    if ($null -ne $tb -and -not $tb.IsReadOnly) { return }
    Set-CerCtxRowFocus $grid $row
}
function Invoke-CerCtxUp($win, $e) {
    $src = $e.OriginalSource
    if (Test-CerCtxSkip $src) { return }
    $tb = Get-Ancestor $src ([System.Windows.Controls.TextBox])
    $grid = Get-Ancestor $src ([System.Windows.Controls.DataGrid])
    $row = $(if ($null -ne $grid) { Get-Ancestor $src ([System.Windows.Controls.DataGridRow]) } else { $null })
    if ($null -ne $tb -and ($null -eq $row -or -not $tb.IsReadOnly)) {
        if ($tb.IsEnabled -and (Show-CerTextCtx $win $tb $false)) { $e.Handled = $true }
        return
    }
    if ($null -eq $grid -or $state.Ctx.Own.ContainsKey((Get-CerId $grid))) { return }
    $cell = Get-Ancestor $src ([System.Windows.Controls.DataGridCell])
    if (Show-CerGridCtx $win $grid $row $cell $false) { $e.Handled = $true }
}
function Invoke-CerCtxKey($win, $e) {
    $k = $(if ($e.Key -eq [System.Windows.Input.Key]::System) { $e.SystemKey } else { $e.Key })
    $shift = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Shift)
    if (-not ($k -eq [System.Windows.Input.Key]::Apps -or ($k -eq [System.Windows.Input.Key]::F10 -and $shift))) { return }
    $fe = [System.Windows.Input.Keyboard]::FocusedElement
    if ($null -eq $fe) { return }
    $tb = Get-Ancestor $fe ([System.Windows.Controls.TextBox])
    $grid = Get-Ancestor $fe ([System.Windows.Controls.DataGrid])
    if ($null -ne $tb -and ($null -eq $grid -or -not $tb.IsReadOnly)) {
        if (Show-CerTextCtx $win $tb $true) { $e.Handled = $true; $state.Ctx.EatUp = $true }
        return
    }
    if ($null -eq $grid -or $state.Ctx.Own.ContainsKey((Get-CerId $grid))) { return }
    $row = $null; $cell = $null
    if ($null -ne $grid.SelectedItem) { $row = $grid.ItemContainerGenerator.ContainerFromItem($grid.SelectedItem) }
    if ($null -eq $row) { $row = Get-Ancestor $fe ([System.Windows.Controls.DataGridRow]) }
    $fc = Get-Ancestor $fe ([System.Windows.Controls.DataGridCell]); if ($null -ne $fc) { $cell = $fc }
    if (Show-CerGridCtx $win $grid $row $cell $true) { $e.Handled = $true; $state.Ctx.EatUp = $true }
}
# greska u meniju: u audit log (najvise 20 po pokretanju), da se vidi zasto se meni nije otvorio
function Write-CerCtxError([string]$where, $err) {
    $state.Ctx.Err = [int]$state.Ctx.Err + 1
    if ($state.Ctx.Err -gt 20) { return }
    $ln = ''; try { $ln = " (red $($err.InvocationInfo.ScriptLineNumber))" } catch { }
    try { Write-AuditLog "DESNI KLIK $($where): $($err.Exception.Message)$ln" } catch { }
}
# 3.40.1: otvaranje u PreviewMouseRightButtonUp na prozoru (prvo u nizu, kao meniji Problema i Kontakata) - obicni
# MouseRightButtonUp do prozora ne stigne kad ga tabela ili polje vec obrade
function Register-CerCtxWindow($win) {
    $win.Add_PreviewMouseRightButtonDown({ param($s, $e) try { Invoke-CerCtxDown $s $e } catch { Write-CerCtxError 'oznaka reda' $_ } })
    $win.Add_PreviewMouseLeftButtonDown({ param($s, $e) try { Invoke-CerHdrFltDown $s $e } catch { Write-CerCtxError 'filter kolone' $_ } })     # 3.44.0
    $win.Add_PreviewMouseLeftButtonUp({ param($s, $e) try { Invoke-CerHdrFltUp $s $e } catch { Write-CerCtxError 'filter kolone' $_ } })         # 3.45.0: otvara se na pustanje
    $win.Add_PreviewMouseRightButtonUp({ param($s, $e) try { Invoke-CerCtxUp $s $e } catch { Write-CerCtxError 'otvaranje' $_ } })
    $win.Add_PreviewKeyDown({ param($s, $e) try { Invoke-CerCtxKey $s $e } catch { Write-CerCtxError 'taster Meni' $_ } })
    $win.Add_PreviewKeyUp({
        param($s, $e)
        if (-not $state.Ctx.EatUp) { return }
        $k = $(if ($e.Key -eq [System.Windows.Input.Key]::System) { $e.SystemKey } else { $e.Key })
        if ($k -eq [System.Windows.Input.Key]::Apps -or $k -eq [System.Windows.Input.Key]::F10) { $state.Ctx.EatUp = $false; $e.Handled = $true }
    })
}

# ---------- Popup uz kontrolu: domacin u stablu prozora (boje teme i stilovi vaze i u Popup-u) ----------
function Get-CerHostPanel($el) {
    $p = $el
    while ($null -ne $p) {
        $p = [System.Windows.LogicalTreeHelper]::GetParent($p)
        if ($p -is [System.Windows.Controls.Panel]) { return $p }
    }
    return $null
}
# Prazan meni (Popup + okvir + StackPanel) pored $anchor; stavke dodaje Add-CerMenuItem
function New-CerPopupMenu($win, $anchor, [double]$minWidth = 280) {
    $pop = New-Object System.Windows.Controls.Primitives.Popup
    $pop.PlacementTarget = $anchor; $pop.Placement = 'Bottom'; $pop.VerticalOffset = 4
    $pop.StaysOpen = $false; $pop.AllowsTransparency = $true; $pop.PopupAnimation = 'None'
    $bd = New-Object System.Windows.Controls.Border
    $bd.Margin = New-Object System.Windows.Thickness(0, 0, 16, 16); $bd.Padding = New-Object System.Windows.Thickness(5)
    $bd.MinWidth = $minWidth; $bd.CornerRadius = New-Object System.Windows.CornerRadius(8); $bd.BorderThickness = New-Object System.Windows.Thickness(1)
    $bd.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardBrush')
    $bd.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
    $fx = New-Object System.Windows.Media.Effects.DropShadowEffect
    $fx.BlurRadius = 16; $fx.ShadowDepth = 4; $fx.Direction = 270; $fx.Opacity = 0.22
    $bd.Effect = $fx
    $sp = New-Object System.Windows.Controls.StackPanel
    $bd.Child = $sp; $pop.Child = $bd
    $hp = Get-CerHostPanel $anchor
    if ($null -ne $hp) { [void]$hp.Children.Add($pop) }
    return @{ Pop = $pop; Panel = $sp }
}

# ---------- dugme "Izvoz" (cijela aplikacija): padajuci meni Excel / PDF ----------
# $excel / $pdf: radnje (scriptblock). PDF nudi oblik ispisa (Show-PdfOptions).
function Set-CerExportButton($win, $btn, [scriptblock]$excel, [scriptblock]$pdf) {
    $sp = New-Object System.Windows.Controls.StackPanel; $sp.Orientation = 'Horizontal'
    $ic = New-Object System.Windows.Controls.TextBlock
    $ic.FontFamily = $win.FindResource('IconFont'); $ic.Text = [string][char]0xE74E; $ic.Margin = New-Object System.Windows.Thickness(0, 1, 9, 0); $ic.VerticalAlignment = 'Center'
    $tx = New-Object System.Windows.Controls.TextBlock; $tx.Text = 'Izvoz'; $tx.VerticalAlignment = 'Center'
    $ch = New-Object System.Windows.Controls.TextBlock
    $ch.FontFamily = $win.FindResource('IconFont'); $ch.Text = [string][char]0xE70D; $ch.FontSize = 10; $ch.Margin = New-Object System.Windows.Thickness(10, 2, 0, 0); $ch.VerticalAlignment = 'Center'
    $ch.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    [void]$sp.Children.Add($ic); [void]$sp.Children.Add($tx); [void]$sp.Children.Add($ch)
    $btn.Content = $sp
    $btn.ToolTip = "Izvoz tabele kako je prikazana (kolone, filteri, sortiranje): Excel ili PDF.`nCtrl+E = odmah u Excel"
    $m = New-CerPopupMenu $win $btn 150
    Initialize-CerMenu $m.Pop $btn
    # 3.40.0: i za desni klik na tabelu (Izvoz u Excel / PDF)
    $state.Ctx.Exp[(Get-CerId $btn)] = @{ Btn = $btn; Excel = $excel; Pdf = $pdf }
    $wid = Get-CerId $win
    if (-not $state.Ctx.ExpWin.ContainsKey($wid)) { $state.Ctx.ExpWin[$wid] = New-Object System.Collections.ArrayList }
    [void]$state.Ctx.ExpWin[$wid].Add($btn)
    [void](Add-CerMenuItem $win $m.Pop $m.Panel ([string][char]0xE9F9) 'Excel' '' '' $excel)
    [void](Add-CerMenuItem $win $m.Pop $m.Panel ([string][char]0xEA90) 'PDF' '' '' $pdf)
}

# ---------- tabela kakva je prikazana, za PDF (vidljive kolone, redoslijed, format kolone) ----------
$PdfCulture = [Globalization.CultureInfo]::GetCultureInfo('en-US')        # isto kao u tabelama (WPF)
function Get-GridDisplay($grid) {
    $view = $grid.ItemsSource
    if ($null -eq $view -or $view -isnot [System.Data.DataView] -or $view.Count -eq 0) { return $null }
    $cols = New-Object System.Collections.ArrayList
    $numTypes = @([int], [long], [decimal], [double], [single], [int16], [byte])
    foreach ($c in @($grid.Columns | Sort-Object DisplayIndex)) {
        if ($c.Visibility -ne [System.Windows.Visibility]::Visible) { continue }
        $p = $null; $fmt = $null
        $isPic = $false
        foreach ($x in $ExportPicCols) { if ([object]::ReferenceEquals($x, $c)) { $isPic = $true } }
        if ($isPic) {
            if ($view.Table.Columns.Contains($c.SortMemberPath) -and $view.Table.Columns.Contains('Ident')) { [void]$cols.Add([pscustomobject]@{ Head = [string]$c.Header; Path = $c.SortMemberPath; Fmt = $null; W = 56.0; Right = $false; Pic = $true }) }
            continue
        }
        foreach ($x in $ExportExtra) { if ([object]::ReferenceEquals($x.Col, $c)) { $p = $x.Path } }
        if (-not $p -and $c -is [System.Windows.Controls.DataGridBoundColumn] -and $c.Binding -and $c.Binding.Path) { $p = $c.Binding.Path.Path; $fmt = $c.Binding.StringFormat }
        if (-not $p -and $c.SortMemberPath) { $p = $c.SortMemberPath }
        if (-not $p -or $p -eq 'Oznaci' -or -not $view.Table.Columns.Contains($p)) { continue }
        $t = $view.Table.Columns[$p].DataType
        if (-not $fmt -and $c -isnot [System.Windows.Controls.DataGridBoundColumn] -and ($t -eq [decimal] -or $t -eq [double])) { $fmt = 'N2' }      # kolona sa sablonom (npr. cijena sa akcijom)
        $old = $null                                                     # cijena sa akcijom (3.42.0): redovna precrtana u istoj celiji
        if ($view.Table.Columns.Contains('AkcBoja')) { foreach ($x in $ExportAkc) { if ([object]::ReferenceEquals($x.Col, $c) -and $view.Table.Columns.Contains([string]$x.Old)) { $old = [string]$x.Old } } }
        [void]$cols.Add([pscustomobject]@{ Head = [string]$c.Header; Path = $p; Fmt = $fmt; W = [Math]::Max(30.0, [double]$c.ActualWidth); Right = ($numTypes -contains $t); Pic = $false; AkcOld = $old })
    }
    if ($cols.Count -eq 0) { return $null }
    $rows = New-Object System.Collections.ArrayList
    $set = New-Object 'System.Collections.Generic.HashSet[string]'
    $klas = $null                                                         # 3.45.0: primarna klasifikacija za PDF u vise fajlova
    $kCol = $(if ($view.Table.Columns.Contains('Klasifikacija')) { 'Klasifikacija' } else { '' })
    if ($kCol) { $klas = New-Object System.Collections.ArrayList }
    foreach ($drv in $view) {
        if ($kCol) { $kv = $drv[$kCol]; [void]$klas.Add($(if ($null -eq $kv -or $kv -is [System.DBNull]) { '' } else { ([string]$kv).Trim() })) }
        $vals = New-Object string[] $cols.Count
        for ($i = 0; $i -lt $cols.Count; $i++) {
            $v = $drv[$cols[$i].Path]
            if ($cols[$i].Pic) {
                # slika artikla (3.37.0): oznaka sa kljucem slike (Export-CerPdf crta sliku)
                $vals[$i] = ''
                if ($null -ne $v -and $v -isnot [System.DBNull] -and [long]$v -gt 0) { $key = ([string]$drv['Ident']).Trim().ToUpperInvariant() + '|' + [long]$v; [void]$set.Add($key); $vals[$i] = $APicMark + $key }
                continue
            }
            $vals[$i] = $(if ($null -eq $v -or $v -is [System.DBNull]) { '' }
                          elseif ($cols[$i].Fmt) { [string]::Format($PdfCulture, '{0:' + ($cols[$i].Fmt -replace '^\{0:|\}$', '') + '}', $v) }
                          elseif ($v -is [datetime]) { $v.ToString('dd.MM.yyyy') }
                          elseif ($v -is [bool]) { $(if ($v) { 'DA' } else { '' }) }
                          else { [string]$v })
            if ($cols[$i].AkcOld -and $vals[$i] -and [string]$drv['AkcBoja'] -eq 'on') {
                $ov = $drv[$cols[$i].AkcOld]
                if ($null -ne $ov -and $ov -isnot [System.DBNull] -and [decimal]$ov -ne [decimal]$v) {
                    $os = $(if ($cols[$i].Fmt) { [string]::Format($PdfCulture, '{0:' + ($cols[$i].Fmt -replace '^\{0:|\}$', '') + '}', $ov) } else { [string]$ov })
                    $vals[$i] = $AkcMark + $os + [char]2 + $vals[$i]
                }
            }
        }
        [void]$rows.Add($vals)
    }
    $pcs = [int[]]@(for ($i = 0; $i -lt $cols.Count; $i++) { if ($cols[$i].Pic) { $i } })
    return @{ Heads = [string[]]@($cols | ForEach-Object { $_.Head }); Rows = $rows; W = [double[]]@($cols | ForEach-Object { $_.W })
              Align = [string[]]@($cols | ForEach-Object { if ($_.Right) { 'R' } else { 'L' } })
              Pics = $(if ($pcs.Count -gt 0) { @{ Cols = $pcs; List = [string[]]@($set) } } else { $null })
              Klas = $(if ($null -ne $klas) { [string[]]$klas.ToArray() } else { $null }) }
}
# PDF bez slika: tabela bez kolone Slika; kolona za grupe ($grp.Col) se pomjeri
function Remove-GridDisplayPicCols($d, $grp) {
    $pc = @($d.Pics.Cols)
    $keep = @(for ($i = 0; $i -lt $d.Heads.Count; $i++) { if ($pc -notcontains $i) { $i } })
    $rows = New-Object System.Collections.ArrayList($d.Rows.Count)
    foreach ($vals in $d.Rows) { $nv = New-Object string[] $keep.Count; for ($j = 0; $j -lt $keep.Count; $j++) { $nv[$j] = $vals[$keep[$j]] }; [void]$rows.Add($nv) }
    if ($null -ne $grp -and [int]$grp.Col -ge 0) { $grp.Col = [array]::IndexOf([int[]]$keep, [int]$grp.Col); if ($grp.Col -lt 0) { $grp.Mode = '' } }
    return @{ Heads = [string[]]@($keep | ForEach-Object { $d.Heads[$_] }); Rows = $rows; W = [double[]]@($keep | ForEach-Object { $d.W[$_] })
              Align = [string[]]@($keep | ForEach-Object { $d.Align[$_] }); Pics = $null }
}

# ---------- oblik ispisa PDF-a (cijela aplikacija) ----------
$PdfShapes = [ordered]@{
    standard = @{ Name = 'Standardni (A4 položeno)';            Desc = 'Za većinu tabela; slova 8 pt.';                                  Landscape = $true;  Font = 8.0; Pad = 4; Zebra = $true;  Lines = $false; Fill = $true }
    portrait = @{ Name = 'Uspravno (A4)';                       Desc = 'Za uže tabele i spiskove (do ~6 kolona).';                      Landscape = $false; Font = 8.0; Pad = 4; Zebra = $true;  Lines = $false; Fill = $true }
    compact  = @{ Name = 'Kompaktni (A4 položeno, sitnija slova)'; Desc = 'Više kolona i redova po strani; slova 6,5 pt.';                Landscape = $true;  Font = 6.5; Pad = 2; Zebra = $true;  Lines = $false; Fill = $true }
    print    = @{ Name = 'Za štampu (bez sjenčenja)';           Desc = 'Crno-bijelo, uokvirene ćelije - čitljivo i štedi toner.';      Landscape = $true;  Font = 8.0; Pad = 4; Zebra = $false; Lines = $true;  Fill = $false }
}
# Prozor sa oblikom ispisa; $null = odustao. Zadnji izbor se pamti (config.ini [Izvoz]).
# 3.32.0: izgled tabele - obicna, grupe po koloni (traka sa nazivom grupe) ili svaka grupa na novoj strani, uz zbir po grupi;
# $heads / $align = kolone tabele (R = brojcana); izbor se pamti po tabeli dok je Cer IT otvoren
function Show-PdfOptions($owner, [string]$title, [int]$nRows, [int]$nCols, [string[]]$heads = $null, [string[]]$align = $null, $pics = $null, $disp = $null) {
    $w = New-WpfWindow (Get-CerText 'xaml\pdfopt.xaml')
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $o = @{ Win = $w; Ok = $false; Radios = @{}; GroupIdx = (New-Object System.Collections.ArrayList); HasNum = $false }
    foreach ($n in @('PoInfo', 'PoTitle', 'PoShapes', 'PoFirm', 'PoZebra', 'PoLines', 'PoMsg', 'PoOk', 'PoGroup', 'PoGroupCol', 'PoGroupSum', 'PoGroupHint', 'PoPicPanel', 'PoPicSize', 'PoPicHint', 'PoSplit', 'PoSplitLbl', 'PoSplitHint', 'PoSplitName', 'PoTblHost')) { $o[$n] = $w.FindName($n) }
    if ($null -ne $o.PoTblHost) { $o.TblPick = New-CerTblPicker $o.PoTblHost $null -Simple; Set-CerTblPick $o.TblPick $TblLook }      # 3.72.0
    $o.Disp = $disp
    $o.Pics = $pics
    $o.TitleDef = $title
    $state.PdfOpt = $o
    $o.PoInfo.Text = "$nRows redova, $nCols kolona - kako je tabela sada prikazana (kolone, filteri, sortiranje)."
    $o.PoTitle.Text = $title
    $saved = [string]$state.ColPrefs['__PdfOblik']
    $def = $(if ($PdfShapes.Contains($saved)) { $saved } elseif ($nCols -le 6) { 'portrait' } elseif ($nCols -gt 14) { 'compact' } else { 'standard' })
    foreach ($k in $PdfShapes.Keys) {
        $s = $PdfShapes[$k]
        $rb = New-Object System.Windows.Controls.RadioButton
        $rb.GroupName = 'PdfShape'; $rb.Tag = $k; $rb.Margin = New-Object System.Windows.Thickness(0, 0, 0, 8); $rb.VerticalContentAlignment = 'Top'
        $sp = New-Object System.Windows.Controls.StackPanel; $sp.Margin = New-Object System.Windows.Thickness(4, -1, 0, 0)
        $t1 = New-Object System.Windows.Controls.TextBlock; $t1.Text = $s.Name; $t1.FontWeight = 'SemiBold'
        $t2 = New-Object System.Windows.Controls.TextBlock; $t2.Text = $s.Desc; $t2.FontSize = 11.5; $t2.TextWrapping = 'Wrap'
        $t2.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$sp.Children.Add($t1); [void]$sp.Children.Add($t2)
        $rb.Content = $sp
        $rb.Add_Checked({ param($s, $e) $sh = $PdfShapes[[string]$s.Tag]; $state.PdfOpt.PoZebra.IsChecked = $sh.Zebra; $state.PdfOpt.PoLines.IsChecked = $sh.Lines })
        [void]$o.PoShapes.Children.Add($rb)
        $o.Radios[$k] = $rb
    }
    $o.Radios[$def].IsChecked = $true
    $hasFirm = [bool]($state.Company -and ($state.Company.Naziv -or $state.Company.Logo))
    $o.PoFirm.IsEnabled = $hasFirm
    $o.PoFirm.IsChecked = $hasFirm -and ([string]$state.ColPrefs['__PdfFirma'] -ne '0')
    if (-not $hasFirm) { $o.PoFirm.ToolTip = 'Naziv i logo firme se podešavaju u Podešavanja - Kompanija.' }
    if ($def -eq 'portrait' -and $nCols -gt 8) { Set-Msg $o.PoMsg 'Za ovoliko kolona bolji je položen oblik.' 'muted' }
    # izgled tabele: kolone za grupe = tekstualne i datumske (ne brojcane)
    foreach ($t in @('Obična tabela', 'Grupe po koloni (traka sa nazivom grupe)', 'Svaka grupa na novoj strani')) { [void]$o.PoGroup.Items.Add($t) }
    if ($null -ne $heads) {
        for ($i = 0; $i -lt $heads.Count; $i++) {
            if ($null -ne $align -and $i -lt $align.Count -and $align[$i] -eq 'R') { $o.HasNum = $true; continue }
            if ($null -ne $pics -and @($pics.Cols) -contains $i) { continue }                  # kolona Slika nije za grupe
            [void]$o.GroupIdx.Add($i); [void]$o.PoGroupCol.Items.Add($heads[$i])
        }
    }
    $gDef = 0
    foreach ($rx in @('klasifikac', 'brend|proizvo|objekat|kupac|status|vrsta|sektor|grupa|dobavlja')) {
        $hit = @(for ($i = 0; $i -lt $o.PoGroupCol.Items.Count; $i++) { if ([string]$o.PoGroupCol.Items[$i] -match "(?i)$rx") { $i } })
        if ($hit.Count -gt 0) { $gDef = $hit[0]; break }
    }
    $o.PoGroup.SelectedIndex = 0; $o.PoGroupCol.SelectedIndex = $(if ($o.PoGroupCol.Items.Count) { $gDef } else { -1 })
    $mem = $null; if ($null -ne $state.PdfGroupMem) { $mem = $state.PdfGroupMem[$title] }
    if ($null -ne $mem) {
        $o.PoGroup.SelectedIndex = [int]$mem.Mode
        $gi = [array]::IndexOf([string[]]@($o.PoGroupCol.Items), [string]$mem.Col); if ($gi -ge 0) { $o.PoGroupCol.SelectedIndex = $gi }
        $o.PoGroupSum.IsChecked = [bool]$mem.Sum
    }
    if ($o.PoGroupCol.Items.Count -eq 0) { $o.PoGroup.SelectedIndex = 0; $o.PoGroup.IsEnabled = $false }
    $o.PoGroupSum.IsEnabled = $o.HasNum
    # 3.45.0: jedan fajl ili poseban PDF za svaku vrijednost kolone (tekstualne kolone kao za grupe + Primarna klasifikacija)
    $o.SplitKeys = New-Object System.Collections.ArrayList
    [void]$o.SplitKeys.Add($null); [void]$o.PoSplit.Items.Add($CerSplitNone)
    if ($null -ne $disp) {
        for ($j = 0; $j -lt $o.GroupIdx.Count; $j++) {
            $ci = [int]$o.GroupIdx[$j]
            [void]$o.SplitKeys.Add(@{ Kind = 'col'; Idx = $ci; Text = $heads[$ci] }); [void]$o.PoSplit.Items.Add('Poseban fajl za svaku vrijednost: ' + $heads[$ci])
            if ($null -ne $disp.Klas -and $heads[$ci] -match '^(?i)\s*klasifikacija') { [void]$o.SplitKeys.Add(@{ Kind = 'klas1'; Idx = $ci; Text = 'Primarna klasifikacija' }); [void]$o.PoSplit.Items.Add('Poseban fajl za svaku vrijednost: Primarna klasifikacija (P01, P02...)') }
        }
        if ($null -ne $disp.Klas -and @($o.SplitKeys | Where-Object { $null -ne $_ -and $_.Kind -eq 'klas1' }).Count -eq 0) {
            [void]$o.SplitKeys.Add(@{ Kind = 'klas1'; Idx = -1; Text = 'Primarna klasifikacija' }); [void]$o.PoSplit.Items.Add('Poseban fajl za svaku vrijednost: Primarna klasifikacija (P01, P02...)')
        }
        if ($null -ne $disp.Pics -and @($disp.Pics.Cols).Count -gt 0) {          # 3.46.0: sa slikom / bez slike
            [void]$o.SplitKeys.Add(@{ Kind = 'pic'; Idx = [int]@($disp.Pics.Cols)[0]; Text = 'Slika artikla' }); [void]$o.PoSplit.Items.Add('Poseban fajl za Sliku artikla (sa slikom / bez slike)')
        }
    }
    if ($o.SplitKeys.Count -le 1) { foreach ($x in @($o.PoSplit, $o.PoSplitLbl, $o.PoSplitName)) { if ($null -ne $x) { Show-Visible $x $false } } }
    else {
        $ui = Initialize-CerSplitNameUi $o.PoSplitName { Update-PdfSplitHint }          # 3.46.0: pravilo za nazive fajlova
        if ($null -ne $ui) { $o.SplitBox = $ui.Box; $o.SplitPrev = $ui.Prev }
        $o.PoTitle.Add_TextChanged({ Update-PdfSplitHint })
        $si = 0
        if ($null -ne $state.PdfSplitMem) { $si = [array]::IndexOf([string[]]@($o.PoSplit.Items), [string]$state.PdfSplitMem[$title]); if ($si -lt 0) { $si = 0 } }
        $o.PoSplit.SelectedIndex = $si
        $o.PoSplit.Add_SelectionChanged({ Update-PdfSplitHint })
    }
    $o.PoGroup.Add_SelectionChanged({ Update-PdfGroupState })
    $o.PoGroupCol.Add_SelectionChanged({ Update-PdfGroupState })
    foreach ($ev in @('Add_Checked', 'Add_Unchecked')) { $o.PoGroupSum.$ev({ Update-PdfGroupState }) }
    Update-PdfGroupState
    # slike artikala (3.37.0): velicina slike u redu (ili bez slika)
    if ($null -ne $pics -and $null -ne $o.PoPicPanel) {
        $o.PoPicPanel.Visibility = 'Visible'
        $o.PicN = @($pics.List).Count
        $o.PicMiss = (Get-APicMissing ([string[]]$pics.List)).Count
        Initialize-APicSizeCombo $o.PoPicSize { $po = $state.PdfOpt; if ($null -ne $po) { $po.PoPicHint.Text = Get-APicSizeHint (Get-APicSizeFromCombo $po.PoPicSize) $po.PicN $po.PicMiss -Pdf } }
        $o.PoPicHint.Text = Get-APicSizeHint (Get-APicSizeFromCombo $o.PoPicSize) $o.PicN $o.PicMiss -Pdf
    }
    Update-PdfSplitHint
    $o.PoOk.Add_Click({ $state.PdfOpt.Ok = $true; $state.PdfOpt.Win.Close() })
    $w.Add_ContentRendered({ [void]$state.PdfOpt.PoOk.Focus() })
    [void]$w.ShowDialog()
    $state.PdfOpt = $null
    if (-not $o.Ok) { return $null }
    $k = @($o.Radios.Keys | Where-Object { $o.Radios[$_].IsChecked -eq $true })[0]
    $s = $PdfShapes[$k]
    $firm = ($o.PoFirm.IsChecked -eq $true)
    $upd = [ordered]@{}
    if ([string]$state.ColPrefs['__PdfOblik'] -ne $k) { $upd['Izvoz/PdfOblik'] = $k }
    if ($hasFirm -and [string]$state.ColPrefs['__PdfFirma'] -ne $(if ($firm) { '1' } else { '0' })) { $upd['Izvoz/PdfFirma'] = $(if ($firm) { '1' } else { '0' }) }
    if ($upd.Count -and (Update-IniFile $IniFile $upd)) { $state.ColPrefs['__PdfOblik'] = $k; if ($hasFirm) { $state.ColPrefs['__PdfFirma'] = $(if ($firm) { '1' } else { '0' }) } }
    $gm = [Math]::Max(0, $o.PoGroup.SelectedIndex); $gc = $o.PoGroupCol.SelectedIndex
    if ($null -eq $state.PdfGroupMem) { $state.PdfGroupMem = @{} }
    $state.PdfGroupMem[$title] = @{ Mode = $gm; Col = [string]$o.PoGroupCol.SelectedItem; Sum = ($o.PoGroupSum.IsChecked -eq $true) }
    $grp = @{ Mode = @('', 'GRUPE', 'STRANE')[$gm]; Col = $(if ($gc -ge 0) { [int]$o.GroupIdx[$gc] } else { -1 }); Sum = ($o.HasNum -and $o.PoGroupSum.IsChecked -eq $true) }
    if ($grp.Col -lt 0) { $grp.Mode = '' }
    $picPx = 0
    if ($null -ne $pics -and $o.PoPicPanel.Visibility -eq 'Visible') { $picPx = Get-APicSizeFromCombo $o.PoPicSize; Save-APicPx $picPx }
    $sk = $null
    if ($o.SplitKeys.Count -gt 1 -and $o.PoSplit.SelectedIndex -ge 1) { $sk = $o.SplitKeys[$o.PoSplit.SelectedIndex] }
    if ($null -eq $state.PdfSplitMem) { $state.PdfSplitMem = @{} }
    if ($o.SplitKeys.Count -gt 1) { $state.PdfSplitMem[$title] = [string]$o.PoSplit.SelectedItem }
    $rule = ''
    if ($null -ne $sk -and $null -ne $o.SplitBox) { $rule = $o.SplitBox.Text.Trim(); Save-CerSplitRule $rule }       # 3.46.0
    return @{ Rule = $rule; Title = $(if ($o.PoTitle.Text.Trim()) { $o.PoTitle.Text.Trim() } else { $title }); Shape = $k; Landscape = $s.Landscape; Font = $s.Font; Pad = $s.Pad
              Fill = $s.Fill; Zebra = ($o.PoZebra.IsChecked -eq $true); Lines = ($o.PoLines.IsChecked -eq $true); Firm = $firm; Group = $grp; PicPx = $picPx
              Look = $(if ($null -ne $o.TblPick) { Save-CerTblPref $o.TblPick; Get-CerTblPickLook $o.TblPick } else { $TblLook })      # 3.72.0: boje tabele
              Split = $sk; SplitText = $(if ($null -ne $sk) { [string]$sk.Text } else { '' }) }
}
function Update-PdfSplitHint {
    $o = $state.PdfOpt
    if ($null -eq $o -or $null -eq $o.PoSplit) { return }
    $sk = $null
    if ($o.SplitKeys.Count -gt 1 -and $o.PoSplit.SelectedIndex -ge 1) { $sk = $o.SplitKeys[$o.PoSplit.SelectedIndex] }
    if ($null -eq $sk -or $null -eq $o.Disp) {
        Show-Visible $o.PoSplitHint $false; if ($null -ne $o.PoSplitName) { Show-Visible $o.PoSplitName $false }
        $o.PoOk.Content = 'Sačuvaj PDF...'; return
    }
    if ($o.SplitGsIdx -ne $o.PoSplit.SelectedIndex -or $null -eq $o.SplitGs) { $o.SplitGs = Get-CerSplitGroups $o.Disp.Rows $sk $o.Disp.Klas; $o.SplitGsIdx = $o.PoSplit.SelectedIndex }
    $gs = $o.SplitGs
    $o.PoSplitHint.Text = Get-CerSplitHint $gs
    Show-Visible $o.PoSplitHint $true
    if ($null -ne $o.PoSplitName -and $null -ne $o.SplitBox) {
        Show-Visible $o.PoSplitName $true
        $t = $o.PoTitle.Text.Trim(); if (-not $t) { $t = [string]$o.TitleDef }
        $o.SplitPrev.Text = Get-CerSplitPreview $o.SplitBox.Text @{ Title = $t; Col = [string]$sk.Text; Db = $sDb.Text.Trim(); When = (Get-Date) } $gs 'pdf'
    }
    $o.PoOk.Content = 'Sačuvaj ' + (Get-CerFilesWord @($gs).Count) + ' (PDF)...'
}
function Update-PdfGroupState {
    $o = $state.PdfOpt
    if ($null -eq $o -or $null -eq $o.PoGroup) { return }
    $gm = [Math]::Max(0, $o.PoGroup.SelectedIndex)
    $o.PoGroupCol.IsEnabled = ($gm -gt 0 -and $o.PoGroupCol.Items.Count -gt 0)
    $col = [string]$o.PoGroupCol.SelectedItem
    $sum = ($o.PoGroupSum.IsChecked -eq $true)
    $o.PoGroupHint.Text = $(if ($gm -eq 0) { 'Redovi kako su prikazani' + $(if ($sum) { ', na kraju red UKUPNO (zbir brojčanih kolona).' } else { '.' }) }
                            elseif ($gm -eq 1) { "Redovi grupisani po koloni $col (po nazivu): svaka grupa počinje trakom sa nazivom i brojem redova" + $(if ($sum) { ', na kraju grupe zbir, na kraju UKUPNO.' } else { '.' }) }
                            else { "Svaka grupa (kolona $col) počinje na novoj strani, sa trakom sa nazivom" + $(if ($sum) { ' i zbirom na kraju; na kraju UKUPNO.' } else { '.' }) })
}
# Redovi za PDF po izabranom izgledu: grupe (traka @{ Band; NewPage }), zbir grupe i UKUPNO (@{ Cells; Bold })
# tekst celije PDF-a za zbir / grupu: cijena sa akcijom (oznaka + stara + [char]2 + nova) -> nova cijena
function Get-PdfCellText([string]$s) {
    if ($s.StartsWith($AkcMark)) { $p = $s.LastIndexOf([char]2); if ($p -gt 0) { return $s.Substring($p + 1).Trim() } }
    return $s.Trim()
}
function Get-PdfGroupedRows($d, $grp) {
    $n = $d.Heads.Count
    $num = @(for ($i = 0; $i -lt $n; $i++) { if ($null -ne $d.Align -and $i -lt $d.Align.Count -and $d.Align[$i] -eq 'R') { $i } })
    $pcs = @(); if ($null -ne $d.Pics) { $pcs = @($d.Pics.Cols) }
    $lbl = 0; for ($i = 0; $i -lt $n; $i++) { if ($num -notcontains $i -and $pcs -notcontains $i) { $lbl = $i; break } }      # ne u koloni Slika
    $mkSum = {
        param($list, [string]$label)
        $cells = New-Object 'string[]' $n
        for ($i = 0; $i -lt $n; $i++) { $cells[$i] = '' }
        $cells[$lbl] = $label
        foreach ($c in $num) {
            $sv = [decimal]0; $dec = 0; $any = $false
            foreach ($r in $list) {
                $t = Get-PdfCellText ([string]$r[$c]); $v = [decimal]0
                if ($t -and [decimal]::TryParse($t, [Globalization.NumberStyles]::Number, $PdfCulture, [ref]$v)) {
                    $sv += $v; $any = $true
                    $p = $t.LastIndexOf('.'); if ($p -ge 0) { $dec = [Math]::Max($dec, $t.Length - $p - 1) }
                }
            }
            if ($any) { $cells[$c] = $sv.ToString("N$([Math]::Min(4, $dec))", $PdfCulture) }
        }
        return @{ Cells = $cells; Bold = $true }
    }
    $out = New-Object System.Collections.ArrayList
    if (-not $grp.Mode) {
        foreach ($r in $d.Rows) { [void]$out.Add($r) }
        if ($grp.Sum) { [void]$out.Add((& $mkSum $d.Rows 'UKUPNO')) }
        return , $out
    }
    $gi = [int]$grp.Col
    $by = @{}
    foreach ($r in $d.Rows) {
        $k = Get-PdfCellText ([string]$r[$gi]); if (-not $k) { $k = '(prazno)' }
        if (-not $by.ContainsKey($k)) { $by[$k] = New-Object System.Collections.ArrayList }
        [void]$by[$k].Add($r)
    }
    $first = $true
    foreach ($k in @($by.Keys | Sort-Object @{ Expression = { ([string]$_).StartsWith('(') } }, @{ Expression = { [string]$_ } })) {
        [void]$out.Add(@{ Band = "$($d.Heads[$gi]): $k  ·  $(Format-GenRows $by[$k].Count)"; NewPage = ($grp.Mode -eq 'STRANE' -and -not $first) })
        foreach ($r in $by[$k]) { [void]$out.Add($r) }
        if ($grp.Sum) { [void]$out.Add((& $mkSum $by[$k] 'Ukupno grupe')) }
        $first = $false
    }
    if ($grp.Sum) { [void]$out.Add((& $mkSum $d.Rows 'UKUPNO')) }
    return , $out
}
# Bilo koja tabela u PDF: oblik ispisa, pa Export-CerPdf (Microsoft Print to PDF)
function Export-GridPdf($grid, [string]$title, $statusTb, $owner) {
    $d = Get-GridDisplay $grid
    if ($null -eq $d) { Set-Msg $statusTb 'Nema podataka za izvoz: tabela je prazna ili nije učitana.' 'err'; return }
    $opt = Show-PdfOptions $owner $title $d.Rows.Count $d.Heads.Count $d.Heads $d.Align $d.Pics $d
    if ($null -eq $opt) { return }
    # 3.45.0: vise PDF fajlova - grupe redova po izabranoj koloni (prije uklanjanja kolone Slika: indeksi kolona su jos isti)
    $split = $null
    if ($null -ne $opt.Split) { $split = Get-CerSplitGroups $d.Rows $opt.Split $d.Klas }
    # slike artikala (3.37.0): slike koje nisu u kesu se ucitaju (Prekini); kolona Slika siroka kao slika - ili PDF bez nje
    if ($null -ne $d.Pics) {
        if ($opt.PicPx -gt 0) {
            if (-not (Initialize-APicFiles $owner (Get-APicGridConn $grid) ([string[]]$d.Pics.List))) { Set-Msg $statusTb 'Izvoz je prekinut (slike).' 'muted'; return }
            $opt.Pics = @{ Px = [int]$opt.PicPx; Files = (Get-APicFilesMap ([string[]]$d.Pics.List)); Cols = [int[]]$d.Pics.Cols }
        } else { $d = Remove-GridDisplayPicCols $d $opt.Group }
    }
    $opt.Align = $d.Align
    $opt.NData = $d.Rows.Count
    $rows = $d.Rows; $sub = "$($d.Rows.Count) redova"
    if ($opt.Group.Mode -or $opt.Group.Sum) {
        $rows = Get-PdfGroupedRows $d $opt.Group                                           # grupe / zbirovi (3.32.0)
        if ($opt.Group.Mode) { $sub += "  ·  $(if ($opt.Group.Mode -eq 'STRANE') { 'svaka grupa na novoj strani' } else { 'grupe' }) po koloni $($d.Heads[$opt.Group.Col])" }
    }
    $file = ((('{0} {1:yyyy-MM-dd HHmm}' -f $opt.Title, (Get-Date)) -replace '[\\/:\*\?"<>\|]', '_').Trim()) + '.pdf'
    if ($null -ne $split) { Export-GridPdfSplit $d $opt $split $file $statusTb $owner; return }
    Export-CerPdf $owner $file $opt.Title "$sub  ·  izvezeno $((Get-Date).ToString('dd.MM.yyyy HH:mm'))" $d.Heads $rows $d.W $statusTb '' $opt
}
# PDF u vise fajlova (3.45.0): isti oblik, grupe i zbirovi u svakom fajlu, samo redovi te vrijednosti; napredak i Prekini
function Export-GridPdfSplit($d, $opt, $groups, [string]$file, $statusTb, $owner) {
    $pdfPrinter = 'Microsoft Print to PDF'
    if (-not ([System.Drawing.Printing.PrinterSettings]::InstalledPrinters -contains $pdfPrinter)) { Set-Msg $statusTb "Na računaru nije instaliran '$pdfPrinter' (Windows: Uključi ili isključi Windows funkcije)." 'err'; return }
    $n = @($groups).Count
    # 3.46.0: folder, nazivi po pravilu iz prozora PDF-a
    $rule = $(if ($opt.Rule) { $opt.Rule } else { Get-CerSplitRule })
    $names = Get-CerSplitNames $rule @{ Title = $opt.Title; Col = [string]$opt.SplitText; Db = $sDb.Text.Trim(); When = (Get-Date) } $groups
    $dir = Select-CerFolder $owner ("Izvoz u PDF: folder za $(Get-CerFilesWord $n) (po: $($opt.SplitText)). Nazivi: $rule") $state.ExportDir
    if (-not $dir) { return }
    $state.ExportDir = $dir
    $paths = [string[]]@($names | ForEach-Object { Join-Path $dir ($_ + '.pdf') })
    if (-not (Confirm-CerSplitOverwrite $owner $paths)) { return }
    $done = 0; $errs = New-Object System.Collections.ArrayList
    $when = (Get-Date).ToString('dd.MM.yyyy HH:mm')
    $state.PicStop = $false
    Set-Busy $owner $true
    try {
        for ($gi = 0; $gi -lt $n; $gi++) {
            if ($state.PicStop) { break }
            $g = $groups[$gi]
            Show-OLoader $owner $true "Pravim PDF $($gi + 1) / $($n):  $($g.Name)" -Cancelable
            Flush-UI $owner
            $d2 = @{ Heads = $d.Heads; Rows = (Select-CerRows $d.Rows $g.Idx); W = $d.W; Align = $d.Align; Pics = $d.Pics }
            $rows = $d2.Rows
            $sub = "$($d2.Rows.Count) redova  ·  $($opt.SplitText): $($g.Name)"
            if ($opt.Group.Mode -or $opt.Group.Sum) { $rows = Get-PdfGroupedRows $d2 $opt.Group }
            $opt.NData = $d2.Rows.Count
            Export-CerPdf $owner '' "$($opt.Title) - $($g.Name)" "$sub  ·  izvezeno $when" $d.Heads $rows $d.W $statusTb $paths[$gi] $opt
            if ($state.LastExport -eq $paths[$gi]) { $done++ } else { [void]$errs.Add("$($g.Name): $($statusTb.Text)") }
        }
    }
    finally { Show-OLoader $owner $false; Set-Busy $owner $false }
    $msg = "Izvezeno u PDF: $done od $(Get-CerFilesWord $n) (po: $($opt.SplitText)), folder: $dir" + $(if ($state.PicStop) { '  (prekinuto)' } else { '' })
    if ($errs.Count -gt 0) { Set-Msg $statusTb ("$msg.  Greške ($($errs.Count)): " + ((@($errs | Select-Object -First 2)) -join ' | ')) 'err' }
    else { Set-Msg $statusTb $msg $(if ($done -gt 0) { 'ok' } else { 'muted' }) }
    if ($done -gt 0) { try { Start-Process -FilePath $dir } catch { } }
}

# ---------- izbor kolona (cijela aplikacija): desni klik na zaglavlje tabele ili dugme "Kolone" ----------
# Skrivene kolone se pamte u config.ini [Kolone] <kljuc> (putanje kolona, zarez); bez zapisa = podrazumijevane ($defaultHidden).
# $labels: tekst u spisku kad zaglavlje nije dovoljno (npr. dvije "Stara cijena"); $onChange: poslije promjene (npr. grupe kolona).
$state.ColPrefs = @{}
if ($ini.ContainsKey('Kolone')) { foreach ($k in @($ini['Kolone'].Keys)) { $state.ColPrefs[$k] = [string]$ini['Kolone'][$k] } }
if ($ini.ContainsKey('Izvoz')) { $state.ColPrefs['__PdfOblik'] = [string]$ini['Izvoz']['PdfOblik']; $state.ColPrefs['__PdfFirma'] = [string]$ini['Izvoz']['PdfFirma']; $state.ColPrefs['__NazivFajlova'] = [string]$ini['Izvoz']['NazivFajlova'] }
$state.ColChoosers = @{}
function Get-CerColPath($c) {
    if ($c -is [System.Windows.Controls.DataGridBoundColumn] -and $null -ne $c.Binding -and $null -ne $c.Binding.Path) { return [string]$c.Binding.Path.Path }
    if ($c.SortMemberPath) { return [string]$c.SortMemberPath }
    return ''
}
function Get-CerChooserCols($cc) { return @($cc.Grid.Columns | Sort-Object DisplayIndex | Where-Object { $p = Get-CerColPath $_; $p -and $p -ne 'Oznaci' -and $cc.Exclude -notcontains $p }) }
# $exclude: kolone kojima upravlja sama aplikacija (npr. Serverska odjava u Sesijama) - nisu u spisku
function Enable-CerColumnChooser($win, $grid, [string]$key, $button = $null, $labels = $null, [string[]]$defaultHidden = @(), [scriptblock]$onChange = $null, [string[]]$exclude = @()) {
    $id = [System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($grid)
    $cc = @{ Win = $win; Grid = $grid; Key = $key; Labels = $(if ($labels) { $labels } else { @{} }); Default = @($defaultHidden); OnChange = $onChange; Exclude = @($exclude)
             Pop = $null; List = $null; Closed = [datetime]::MinValue }
    $saved = $state.ColPrefs[$key]
    $hidden = $(if ($null -ne $saved) { @(([string]$saved) -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ }) } else { @($defaultHidden) })
    foreach ($c in (Get-CerChooserCols $cc)) { $c.Visibility = $(if ($hidden -contains (Get-CerColPath $c)) { [System.Windows.Visibility]::Collapsed } else { [System.Windows.Visibility]::Visible }) }
    $new = -not $state.ColChoosers.ContainsKey($id)
    $state.ColChoosers[$id] = $cc
    if ($new) {
        $grid.Add_PreviewMouseRightButtonUp({
            param($s, $e)
            if ($null -eq (Get-Ancestor $e.OriginalSource ([System.Windows.Controls.Primitives.DataGridColumnHeader]))) { return }
            $c = $state.ColChoosers[[System.Runtime.CompilerServices.RuntimeHelpers]::GetHashCode($s)]
            if ($null -ne $c) { $e.Handled = $true; Show-CerColumnChooser $c $null }
        })
    }
    if ($null -ne $button) {
        $button.Tag = $id
        $button.Add_Click({ param($s, $e) $c = $state.ColChoosers[[int]$s.Tag]; if ($null -ne $c) { Show-CerColumnChooser $c $s } })
    }
    if ($onChange) { & $onChange }
    return $cc
}
function Show-CerColumnChooser($cc, $anchor) {
    if ($null -eq $cc.Pop) {
        $m = New-CerPopupMenu $cc.Win $cc.Grid 250
        $cc.Pop = $m.Pop; $cc.Pop.Tag = $cc
        $hd = New-Object System.Windows.Controls.TextBlock
        $hd.Text = 'KOLONE'; $hd.FontSize = 10.5; $hd.FontWeight = 'SemiBold'; $hd.Margin = New-Object System.Windows.Thickness(10, 6, 10, 6)
        $hd.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$m.Panel.Children.Add($hd)
        $sv = New-Object System.Windows.Controls.ScrollViewer; $sv.MaxHeight = 420; $sv.VerticalScrollBarVisibility = 'Auto'
        $cc.List = New-Object System.Windows.Controls.StackPanel; $cc.List.Margin = New-Object System.Windows.Thickness(10, 0, 10, 4)
        $sv.Content = $cc.List
        [void]$m.Panel.Children.Add($sv)
        $bar = New-Object System.Windows.Controls.StackPanel; $bar.Orientation = 'Horizontal'; $bar.Margin = New-Object System.Windows.Thickness(10, 8, 10, 6)
        foreach ($bt in @(@('Sve', 'all'), @('Podrazumijevane', 'def'))) {
            $b = New-Object System.Windows.Controls.Button; $b.Content = $bt[0]; $b.Height = 30; $b.Padding = New-Object System.Windows.Thickness(12, 0, 12, 0)
            $b.Margin = New-Object System.Windows.Thickness(0, 0, 8, 0); $b.Tag = @{ CC = $cc; Mode = $bt[1] }
            $b.Add_Click({ param($s, $e) Reset-CerColumns $s.Tag.CC $s.Tag.Mode })
            [void]$bar.Children.Add($b)
        }
        [void]$m.Panel.Children.Add($bar)
        $cc.Pop.Add_Closed({ param($s, $e) $s.Tag.Closed = [datetime]::Now })
    }
    if ($null -ne $anchor -and ([datetime]::Now - $cc.Closed).TotalMilliseconds -lt 300) { return }       # klik na dugme dok je otvoren
    Update-CerColumnList $cc
    if ($null -ne $anchor) { $cc.Pop.PlacementTarget = $anchor; $cc.Pop.Placement = 'Bottom' }
    else { $cc.Pop.PlacementTarget = $cc.Grid; $cc.Pop.Placement = 'MousePoint' }
    $cc.Pop.IsOpen = $true
}
function Update-CerColumnList($cc) {
    $cc.List.Children.Clear()
    foreach ($c in (Get-CerChooserCols $cc)) {
        $p = Get-CerColPath $c
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = $(if ($cc.Labels.ContainsKey($p)) { $cc.Labels[$p] } else { [string]$c.Header })
        $cb.IsChecked = ($c.Visibility -eq [System.Windows.Visibility]::Visible)
        $cb.Margin = New-Object System.Windows.Thickness(0, 3, 0, 3)
        $cb.Tag = @{ CC = $cc; Col = $c }
        $cb.Add_Click({
            param($s, $e)
            $t = $s.Tag
            $vis = @(Get-CerChooserCols $t.CC | Where-Object { $_.Visibility -eq [System.Windows.Visibility]::Visible })
            if ($s.IsChecked -ne $true -and $vis.Count -le 1) { $s.IsChecked = $true; return }             # bar jedna kolona ostaje
            $t.Col.Visibility = $(if ($s.IsChecked -eq $true) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
            Save-CerColumns $t.CC
        })
        [void]$cc.List.Children.Add($cb)
    }
}
function Reset-CerColumns($cc, [string]$mode) {
    foreach ($c in (Get-CerChooserCols $cc)) {
        $c.Visibility = $(if ($mode -eq 'def' -and $cc.Default -contains (Get-CerColPath $c)) { [System.Windows.Visibility]::Collapsed } else { [System.Windows.Visibility]::Visible })
    }
    Update-CerColumnList $cc
    Save-CerColumns $cc
}
function Save-CerColumns($cc) {
    $v = (@(Get-CerChooserCols $cc | Where-Object { $_.Visibility -ne [System.Windows.Visibility]::Visible } | ForEach-Object { Get-CerColPath $_ })) -join ','
    if ([string]$state.ColPrefs[$cc.Key] -cne $v -or -not $state.ColPrefs.ContainsKey($cc.Key)) {
        if (Update-IniFile $IniFile ([ordered]@{ "Kolone/$($cc.Key)" = $v })) { $state.ColPrefs[$cc.Key] = $v }
    }
    if ($cc.OnChange) { & $cc.OnChange }
}

# =====================================================================
#  FILTER U ZAGLAVLJU KOLONE (3.44.0) - kao AutoFilter u Excelu, u svim tabelama
# =====================================================================
# Dugme sa levkom u zaglavlju (styles.xaml) otvara: sortiranje rastuce / opadajuce, ukloni filter, pretragu i spisak
# vrijednosti kolone sa kvacicama (kao u Excelu: vrijednosti iz redova koji prolaze ostale filtere, (Prazno) na kraju).
# Filter kolona se dodaje na filter modula: moduli postavljaju svoj filter kroz Set-CerRowFilter (cuva se u
# DataTable.ExtendedProperties), a DataView.RowFilter = (modul) AND (kolone). Filter ostaje i kad se tabela ponovo napuni
# (nova pretraga, osvjezavanje) - kolone kojih vise nema se izbacuju; uklanja se u istom meniju ili desnim klikom.
$state.ColFlt = @{}
$state.HFlt = @{ Pops = @{}; Cur = $null; Timer = $null; Down = $null; LastCol = $null; ClosedAt = [datetime]::MinValue }
# vrijednosti kolone za spisak (brzo i za desetine hiljada redova): razlicite vrijednosti, broj redova, tekst, redoslijed
if (-not ('CerColVals' -as [type])) {
    $ctArgs = @{ TypeDefinition = @'
using System;
using System.Collections;
using System.Collections.Generic;
using System.Data;
using System.Globalization;
public sealed class CerColValEntry {
    public string K; public string T; public object S; public int N; public ArrayList Raw = new ArrayList();
}
public sealed class CerColValResult {
    public List<CerColValEntry> Items = new List<CerColValEntry>();
    public Dictionary<string, CerColValEntry> Map = new Dictionary<string, CerColValEntry>(StringComparer.Ordinal);
    public int Empty;
}
public static class CerColVals {
    static readonly CultureInfo Inv = CultureInfo.InvariantCulture;
    // kind: s = tekst (bez razmaka na krajevima, bez obzira na velika / mala slova), n = broj, d = datum (dan), b = DA / NE
    public static CerColValResult Build(DataRow[] rows, int ci, string kind, string fmt, IFormatProvider cul) {
        CerColValResult res = new CerColValResult();
        foreach (DataRow r in rows) {
            object x = r[ci];
            if (x == null || x is DBNull) { res.Empty++; continue; }
            string k; CerColValEntry e;
            if (kind == "s") {
                string raw = Convert.ToString(x, Inv);
                string t = raw.Trim();
                if (t.Length == 0) { res.Empty++; continue; }
                k = "s:" + t.ToUpperInvariant();
                if (!res.Map.TryGetValue(k, out e)) { e = new CerColValEntry(); e.K = k; e.T = t; e.S = t; res.Map[k] = e; res.Items.Add(e); }
                if (e.Raw.Count < 50 && !e.Raw.Contains(raw)) e.Raw.Add(raw);
            } else if (kind == "n") {
                k = "n:" + ((x is double || x is float) ? Convert.ToDouble(x).ToString("R", Inv) : Convert.ToDecimal(x).ToString("G29", Inv));
                if (!res.Map.TryGetValue(k, out e)) {
                    e = new CerColValEntry(); e.K = k; e.S = Convert.ToDouble(x);
                    string txt = null;
                    if (!string.IsNullOrEmpty(fmt)) { try { txt = fmt.Contains("{") ? string.Format(cul, fmt, x) : string.Format(cul, "{0:" + fmt + "}", x); } catch { txt = null; } }
                    e.T = txt ?? ((IFormattable)x).ToString(null, cul);
                    e.Raw.Add(x); res.Map[k] = e; res.Items.Add(e);
                }
            } else if (kind == "d") {
                DateTime dd = ((DateTime)x).Date;
                k = "d:" + dd.ToString("yyyyMMdd", Inv);
                if (!res.Map.TryGetValue(k, out e)) { e = new CerColValEntry(); e.K = k; e.S = dd; e.T = dd.ToString("dd.MM.yyyy", Inv); res.Map[k] = e; res.Items.Add(e); }
            } else {
                bool b = (bool)x;
                k = b ? "b:1" : "b:0";
                if (!res.Map.TryGetValue(k, out e)) { e = new CerColValEntry(); e.K = k; e.S = b ? 1 : 0; e.T = b ? "DA" : "NE"; res.Map[k] = e; res.Items.Add(e); }
            }
            e.N++;
        }
        if (kind == "s") { StringComparer c = StringComparer.Create(CultureInfo.CurrentCulture, true); res.Items.Sort(delegate (CerColValEntry a, CerColValEntry b) { return c.Compare((string)a.S, (string)b.S); }); }
        else if (kind == "d") { res.Items.Sort(delegate (CerColValEntry a, CerColValEntry b) { return ((DateTime)a.S).CompareTo((DateTime)b.S); }); }
        else { res.Items.Sort(delegate (CerColValEntry a, CerColValEntry b) { return Convert.ToDouble(a.S).CompareTo(Convert.ToDouble(b.S)); }); }
        return res;
    }
    // tabela za spisak: K, Text, Cnt, On, I; mode "in" = oznacene su $sel, "out" = sve osim $sel, "" = sve oznacene
    public static DataTable ToTable(CerColValResult res, string mode, IDictionary sel, IFormatProvider cul) {
        DataTable t = new DataTable();
        t.Columns.Add("K", typeof(string)); t.Columns.Add("Text", typeof(string)); t.Columns.Add("Cnt", typeof(string));
        t.Columns.Add("On", typeof(bool)); t.Columns.Add("I", typeof(int));
        t.BeginLoadData();
        int i = 0;
        foreach (CerColValEntry e in res.Items) { t.Rows.Add(e.K, e.T, e.N.ToString("N0", cul), IsOn(e.K, mode, sel), i++); }
        if (res.Empty > 0) t.Rows.Add("e:", "(Prazno)", res.Empty.ToString("N0", cul), IsOn("e:", mode, sel), i);
        t.EndLoadData();
        t.AcceptChanges();
        return t;
    }
    static bool IsOn(string k, string mode, IDictionary sel) {
        if (sel == null || string.IsNullOrEmpty(mode)) return true;
        return mode == "in" ? sel.Contains(k) : !sel.Contains(k);
    }
}
'@ }
    Add-CerType 'CerColVals' ([string]$ctArgs.TypeDefinition) $(if ($PSVersionTable.PSEdition -ne 'Core') { @('System.Data', 'System.Xml') } else { @() })     # 3.68.0: kes (Windows PowerShell 5.1: System.Data, System.Xml)
}
$colFilterXaml = Get-CerText 'xaml\colFilter.xaml'
$FltInv = [System.Globalization.CultureInfo]::InvariantCulture

function Join-CerFilter([string]$a, [string]$b) {
    if ($a -and $b) { return "($a) AND ($b)" }
    if ($a) { return $a }
    return $b
}
function Get-CerColFltOf($grid) {
    if ($null -eq $grid) { return $null }
    $f = $state.ColFlt[(Get-CerId $grid)]
    if ($null -ne $f -and [object]::ReferenceEquals($f.Grid, $grid)) { return $f }
    return $null
}
# filteri kolona jedne tabele (bez kolone $skip - za spisak vrijednosti te kolone)
function Get-CerColFltExpr($f, [string]$skip = '') {
    if ($null -eq $f) { return '' }
    $parts = New-Object System.Collections.ArrayList
    foreach ($k in $f.Cols.Keys) { if ($k -ne $skip -and $f.Cols[$k].Expr) { [void]$parts.Add('(' + $f.Cols[$k].Expr + ')') } }
    return ($parts -join ' AND ')
}
function Get-CerViewColFlt($view) {
    foreach ($f in @($state.ColFlt.Values)) {
        if ($f.Cols.Count -gt 0 -and [object]::ReferenceEquals($f.Grid.ItemsSource, $view)) { return $f }
    }
    return $null
}
# filter modula za DataView (prvi put: ono sto je modul vec postavio direktno)
function Get-CerModFilter($view) {
    $k = 'CerRF' + (Get-CerId $view)
    $ep = $view.Table.ExtendedProperties
    if (-not $ep.ContainsKey($k)) { $ep[$k] = [string]$view.RowFilter }
    return [string]$ep[$k]
}
# Moduli postavljaju svoj filter samo ovako (umjesto $view.RowFilter = ...): filter kolona iz zaglavlja ostaje.
# Neispravan izraz modula baca gresku kao i prije (moduli to hvataju).
function Set-CerRowFilter($view, [string]$expr) {
    if ($null -eq $view) { return }
    if ($view -isnot [System.Data.DataView]) { $view.RowFilter = $expr; return }
    $view.Table.ExtendedProperties['CerRF' + (Get-CerId $view)] = $expr
    $cf = Get-CerColFltExpr (Get-CerViewColFlt $view)
    if (-not $cf) { $view.RowFilter = $expr; return }
    try { $view.RowFilter = (Join-CerFilter $expr $cf) }
    catch { $view.RowFilter = $expr }
}
# filter (modul + kolone) na trenutni DataView tabele; poziva se i kad tabela dobije nove podatke
function Update-CerColFltView($grid) {
    $f = Get-CerColFltOf $grid
    $v = $grid.ItemsSource
    if ($null -eq $f -or $v -isnot [System.Data.DataView]) { return }
    foreach ($k in @($f.Cols.Keys)) {
        if (-not $v.Table.Columns.Contains($k)) { Set-CerColMark $f.Cols[$k].Col $false; [void]$f.Cols.Remove($k) }
    }
    $mod = Get-CerModFilter $v
    try { $v.RowFilter = (Join-CerFilter $mod (Get-CerColFltExpr $f)) }
    catch {
        foreach ($k in @($f.Cols.Keys)) { Set-CerColMark $f.Cols[$k].Col $false }
        $f.Cols.Clear()
        try { $v.RowFilter = $mod } catch { }
        Show-Toast ('Filter u zaglavlju kolone je uklonjen: ' + $_.Exception.Message) 'err'
    }
}
function Set-CerColMark($col, [bool]$on) {
    if ($null -eq $col) { return }
    try { [System.Windows.Automation.AutomationProperties]::SetItemStatus($col, $(if ($on) { 'F' } else { '' })) } catch { }
}
# brojaci modula (Prikazano / Oznaceno) i prazna tabela poslije promjene filtera
function Update-CerGridCounts($grid) {
    $d = Get-CerGridCtxDef $grid
    if ($null -ne $d -and $d.Count) { try { & $d.Count } catch { } }
    try { Update-OEmpty $grid } catch { }
}
function Set-CerColFilter($grid, $cd, $info) {
    $f = Get-CerColFltOf $grid
    if ($null -eq $f) {
        if ($null -eq $info) { return }
        $f = @{ Grid = $grid; Cols = @{}; Hooked = $false }
        $state.ColFlt[(Get-CerId $grid)] = $f
    }
    if ($null -eq $info) { [void]$f.Cols.Remove($cd.Path); Set-CerColMark $cd.Col $false }
    else { $info.Col = $cd.Col; $info.Head = $cd.Head; $f.Cols[$cd.Path] = $info; Set-CerColMark $cd.Col $true }
    $w = [System.Windows.Window]::GetWindow($grid)
    if ($null -ne $w) { $w.Cursor = [System.Windows.Input.Cursors]::Wait }
    try {
        if (-not $f.Hooked) {
            # nova pretraga / osvjezavanje (novi DataView): filter kolona se primijeni i na nove podatke
            $dpd = [System.ComponentModel.DependencyPropertyDescriptor]::FromProperty([System.Windows.Controls.ItemsControl]::ItemsSourceProperty, [System.Windows.Controls.DataGrid])
            $dpd.AddValueChanged($grid, [System.EventHandler]{ param($s, $e) try { Update-CerColFltView $s } catch { } })
            $f.Hooked = $true
        }
        Update-CerColFltView $grid
        Update-CerGridCounts $grid
    }
    finally { if ($null -ne $w) { $w.ClearValue([System.Windows.FrameworkElement]::CursorProperty) } }
}
function Clear-CerColFilters($grid) {
    $f = Get-CerColFltOf $grid
    if ($null -eq $f) { return }
    foreach ($k in @($f.Cols.Keys)) { Set-CerColMark $f.Cols[$k].Col $false }
    $f.Cols.Clear()
    $v = $grid.ItemsSource
    if ($v -is [System.Data.DataView]) { try { $v.RowFilter = (Get-CerModFilter $v) } catch { } }
    Update-CerGridCounts $grid
}
# sortiranje kao klik na zaglavlje (postuje i posebno sortiranje modula - dogadjaj Sorting)
function Invoke-CerHdrSort($grid, $col, [bool]$asc) {
    if ($null -eq $col -or -not $col.CanUserSort -or -not $grid.CanUserSortColumns) { return }
    $col.SortDirection = $(if ($asc) { $null } else { [System.ComponentModel.ListSortDirection]::Ascending })
    $m = [System.Windows.Controls.DataGrid].GetMethod('OnSorting', [System.Reflection.BindingFlags]'Instance, NonPublic')
    [void]$m.Invoke($grid, [object[]]@((New-Object System.Windows.Controls.DataGridSortingEventArgs($col))))
}
function Get-CerColKind([type]$t) {
    if ($t -eq [string]) { return 's' }
    if ($t -eq [datetime]) { return 'd' }
    if ($t -eq [bool]) { return 'b' }
    if ($t -in @([int], [long], [int16], [byte], [sbyte], [uint16], [uint32], [uint64], [decimal], [double], [single])) { return 'n' }
    return 'x'
}
function Format-CerNumLit($r) {
    if ($r -is [double] -or $r -is [single]) { return ([double]$r).ToString('R', $FltInv) }
    return ([System.IFormattable]$r).ToString($null, $FltInv)
}
# Vrijednosti kolone iz redova koji prolaze filter modula i ostale filtere kolona; $sel = aktivni filter kolone (oznake)
# Rezultat: @{ Kind; Table (K, Text, Cnt, On, I); Map (K -> stavka: T, Raw, S, N) } ili $null (tip kolone bez filtera)
function Get-CerColValues($grid, $cd) {
    $v = $grid.ItemsSource
    $tbl = $v.Table
    if (-not $tbl.Columns.Contains($cd.Path)) { return $null }
    $dc = $tbl.Columns[$cd.Path]
    $kind = Get-CerColKind $dc.DataType
    if ($kind -eq 'x') { return $null }
    $f = Get-CerColFltOf $grid
    $other = Join-CerFilter (Get-CerModFilter $v) (Get-CerColFltExpr $f $cd.Path)
    $rows = $null
    try { $rows = $tbl.Select($other) } catch { $rows = $tbl.Select('') }
    $res = [CerColVals]::Build([System.Data.DataRow[]]$rows, $dc.Ordinal, $kind, [string]$cd.Fmt, $PdfCulture)
    $af = $null
    if ($null -ne $f -and $f.Cols.ContainsKey($cd.Path)) { $af = $f.Cols[$cd.Path] }
    $vt = [CerColVals]::ToTable($res, $(if ($null -ne $af) { [string]$af.Mode } else { '' }), $(if ($null -ne $af) { $af.Sel } else { $null }), $PdfCulture)
    $map = $res.Map
    return @{ Kind = $kind; Table = $vt; Map = $map; Path = $cd.Path }
}
# Uslov za DataView.RowFilter iz izabranih vrijednosti: kraca lista - "pripada" (IN) ili "ne pripada" (NOT IN)
# $sel / $uns: stavke (Map) izabrane / neizabrane; $selE / $unsE: (Prazno) izabrano / nije
function Get-CerFltCond([string]$path, [string]$kind, $sel, $uns, [bool]$selE, [bool]$unsE) {
    $c = '[' + $path.Replace('\', '\\').Replace(']', '\]') + ']'
    # dodjela bez $( ): lista sa jednom stavkom bi se razvila u samu stavku (hashtable)
    if (($sel.Count + [int]$selE) -le ($uns.Count + [int]$unsE)) { $mode = 'in'; $list = $sel; $emp = $selE }
    else { $mode = 'out'; $list = $uns; $emp = $unsE }
    $member = ''
    if ($list.Count -gt 0) {
        if ($kind -eq 'd') {
            $rg = @(foreach ($e in $list) { "($c >= #$($e.S.ToString('MM/dd/yyyy', $FltInv))# AND $c < #$($e.S.AddDays(1).ToString('MM/dd/yyyy', $FltInv))#)" })
            $member = '(' + ($rg -join ' OR ') + ')'
        } elseif ($kind -eq 'b') {
            $member = '(' + (@(foreach ($e in $list) { "$c = $(if ([int]$e.S -eq 1) { 'true' } else { 'false' })" }) -join ' OR ') + ')'
        } else {
            $lits = New-Object System.Collections.ArrayList
            foreach ($e in $list) {
                foreach ($r in $e.Raw) { [void]$lits.Add($(if ($kind -eq 's') { "'" + ([string]$r).Replace("'", "''") + "'" } else { Format-CerNumLit $r })) }
            }
            $member = "$c IN (" + ($lits -join ', ') + ')'
        }
    }
    $isE = $(if ($kind -eq 's') { "TRIM(ISNULL($c, '')) = ''" } else { "$c IS NULL" })
    $notE = $(if ($kind -eq 's') { "TRIM(ISNULL($c, '')) <> ''" } else { "$c IS NOT NULL" })
    if ($mode -eq 'in') {
        $p = New-Object System.Collections.ArrayList
        if ($member) { [void]$p.Add($member) }
        if ($emp) { [void]$p.Add($isE) }
        $expr = ($p -join ' OR ')
    } elseif ($emp) {
        $expr = $(if ($member) { "$notE AND NOT ($member)" } else { $notE })
    } else {
        $expr = $(if ($member) { "$isE OR NOT ($member)" } else { '' })
    }
    $keys = @{}
    foreach ($e in $list) { $keys[$e.K] = $true }
    if ($emp) { $keys['e:'] = $true }
    return @{ Mode = $mode; Expr = $expr; Sel = $keys }
}

# ---------- prozorcic filtera (jedan po prozoru, u korijenu prozora - boje teme i stilovi vaze) ----------
function Get-CerHdrFltPop($win) {
    $id = Get-CerId $win
    $m = $state.HFlt.Pops[$id]
    if ($null -ne $m -and [object]::ReferenceEquals($m.Win, $win) -and $null -ne $m.Pop.Parent) { return $m }
    $hp = Get-CerRootPanel $win
    if ($null -eq $hp) { return $null }
    $pop = New-Object System.Windows.Controls.Primitives.Popup
    $pop.StaysOpen = $false; $pop.AllowsTransparency = $true; $pop.PopupAnimation = 'None'
    $pop.Placement = 'Bottom'; $pop.VerticalOffset = 2
    $root = [System.Windows.Markup.XamlReader]::Parse($colFilterXaml)
    $pop.Child = $root
    if ($hp -is [System.Windows.Controls.DockPanel]) { [System.Windows.Controls.DockPanel]::SetDock($pop, [System.Windows.Controls.Dock]::Top) }
    $hp.Children.Insert(0, $pop)
    $m = @{ Win = $win; Pop = $pop; Root = $root }
    foreach ($n in @('FltAsc', 'FltDesc', 'FltClear', 'FltAscT', 'FltDescT', 'FltClearT', 'FltValues', 'FltFind', 'FltAll', 'FltList', 'FltInfo', 'FltOk', 'FltCancel', 'FltNo')) { $m[$n] = $root.FindName($n) }
    $m.FltAsc.Add_Click({ $c = $state.HFlt.Cur; $c.Pop.Pop.IsOpen = $false; try { Invoke-CerHdrSort $c.Grid $c.Col $true } catch { Show-Toast ('Sortiranje nije uspjelo: ' + $_.Exception.Message) 'err' } })
    $m.FltDesc.Add_Click({ $c = $state.HFlt.Cur; $c.Pop.Pop.IsOpen = $false; try { Invoke-CerHdrSort $c.Grid $c.Col $false } catch { Show-Toast ('Sortiranje nije uspjelo: ' + $_.Exception.Message) 'err' } })
    $m.FltClear.Add_Click({ $c = $state.HFlt.Cur; $c.Pop.Pop.IsOpen = $false; Set-CerColFilter $c.Grid $c.Cd $null })
    $m.FltCancel.Add_Click({ $state.HFlt.Cur.Pop.Pop.IsOpen = $false })
    $m.FltOk.Add_Click({ Complete-CerHdrFlt })
    $m.FltAll.Add_Click({
        $c = $state.HFlt.Cur
        $on = ($c.Pop.FltAll.IsChecked -eq $true)
        $vt = $c.Vals.Table
        $vt.BeginLoadData()
        foreach ($drv in $vt.DefaultView) { $drv.Row['On'] = $on }
        $vt.EndLoadData()
        $c.Pop.FltList.Items.Refresh()
        Update-CerHdrFltInfo
    })
    $m.FltList.AddHandler([System.Windows.Controls.Primitives.ButtonBase]::ClickEvent, [System.Windows.RoutedEventHandler]{ param($s, $e) Update-CerHdrFltInfo })
    $m.FltFind.Add_TextChanged({ $t = $state.HFlt.Timer; $t.Stop(); $t.Start() })
    $pop.Add_Closed({ $state.HFlt.ClosedAt = [datetime]::Now; if ($null -ne $state.HFlt.Cur) { $state.HFlt.LastCol = $state.HFlt.Cur.Col } })
    $pop.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'Escape') { $e.Handled = $true; $s.IsOpen = $false; return }
        if ($e.Key -eq 'Return' -and $state.HFlt.Cur.Pop.FltOk.IsEnabled -and $state.HFlt.Cur.Pop.FltValues.Visibility -eq 'Visible') { $e.Handled = $true; Complete-CerHdrFlt }
    })
    $state.HFlt.Pops[$id] = $m
    return $m
}
if ($null -eq $state.HFlt.Timer) {
    $state.HFlt.Timer = New-Object System.Windows.Threading.DispatcherTimer
    $state.HFlt.Timer.Interval = [TimeSpan]::FromMilliseconds(180)
    $state.HFlt.Timer.Add_Tick({
        $state.HFlt.Timer.Stop()
        $c = $state.HFlt.Cur
        if ($null -eq $c -or $null -eq $c.Vals) { return }
        $t = $c.Pop.FltFind.Text.Trim()
        try { $c.Vals.Table.DefaultView.RowFilter = $(if ($t) { Get-RowLike 'Text' $t } else { '' }) } catch { $c.Vals.Table.DefaultView.RowFilter = '' }
        Update-CerHdrFltInfo
    })
}
# "Izabrano N od M", stanje (Oznaci sve) i U redu (bar jedna vrijednost)
function Update-CerHdrFltInfo {
    $c = $state.HFlt.Cur
    if ($null -eq $c -or $null -eq $c.Vals) { return }
    $dv = $c.Vals.Table.DefaultView
    $vis = $dv.Count
    $on = 0
    try { $on = [int]$c.Vals.Table.Compute('COUNT(K)', (Join-CerFilter $dv.RowFilter 'On = true')) } catch { }
    $m = $c.Pop
    $m.FltAll.IsChecked = $(if ($vis -gt 0 -and $on -eq $vis) { $true } elseif ($on -eq 0) { $false } else { $null })
    $all = $c.Vals.Table.Rows.Count
    $m.FltInfo.Text = $(if ($dv.RowFilter) { "Pronađeno: $vis od $all  ·  označeno: $on (U redu = samo pronađene označene)" } else { "Vrijednosti: $all  ·  označeno: $on" })
    $m.FltOk.IsEnabled = ($on -gt 0)
}
# U redu: filter od oznacenih vrijednosti (sa pretragom: samo pronadjene oznacene); sve oznaceno = bez filtera
function Complete-CerHdrFlt {
    $c = $state.HFlt.Cur
    if ($null -eq $c -or $null -eq $c.Vals) { return }
    $vt = $c.Vals.Table
    $dv = $vt.DefaultView
    $vis = @{}
    $searched = [bool]$dv.RowFilter
    if ($searched) { foreach ($drv in $dv) { $vis[[string]$drv.Row['K']] = $true } }
    $sel = New-Object System.Collections.ArrayList; $uns = New-Object System.Collections.ArrayList
    $selE = $false; $unsE = $false
    foreach ($r in $vt.Rows) {
        $k = [string]$r['K']
        $on = ($r['On'] -eq $true) -and ((-not $searched) -or $vis.ContainsKey($k))
        if ($k -eq 'e:') { if ($on) { $selE = $true } else { $unsE = $true }; continue }
        if ($on) { [void]$sel.Add($c.Vals.Map[$k]) } else { [void]$uns.Add($c.Vals.Map[$k]) }
    }
    if ($sel.Count -eq 0 -and -not $selE) { return }
    $c.Pop.Pop.IsOpen = $false
    if ($uns.Count -eq 0 -and -not $unsE) { Set-CerColFilter $c.Grid $c.Cd $null; return }
    $info = Get-CerFltCond $c.Cd.Path $c.Vals.Kind $sel $uns $selE $unsE
    try { Set-CerColFilter $c.Grid $c.Cd $info }
    catch { Show-Toast ('Filter nije uspio: ' + $_.Exception.Message) 'err' }
}
# otvaranje za kolonu $col tabele $grid, ispod zaglavlja $hdr
function Open-CerHdrFlt($win, $grid, $col, $hdr) {
    $m = Get-CerHdrFltPop $win
    if ($null -eq $m) { return }
    $cd = $null
    foreach ($x in (Get-CerCtxCols $grid)) { if ([object]::ReferenceEquals($x.Col, $col)) { $cd = $x } }
    $canSort = ($col.CanUserSort -and $grid.CanUserSortColumns)
    $vals = $null
    if ($null -ne $cd -and $grid.ItemsSource -is [System.Data.DataView]) {
        $win.Cursor = [System.Windows.Input.Cursors]::Wait
        try { $vals = Get-CerColValues $grid $cd } finally { $win.ClearValue([System.Windows.FrameworkElement]::CursorProperty) }
    }
    if (-not $canSort -and $null -eq $vals) { return }
    $kind = $(if ($null -ne $vals) { $vals.Kind } else { 's' })
    switch ($kind) {
        'n' { $m.FltAscT.Text = 'Od najmanjeg do najvećeg'; $m.FltDescT.Text = 'Od najvećeg do najmanjeg' }
        'd' { $m.FltAscT.Text = 'Od najstarijeg do najnovijeg'; $m.FltDescT.Text = 'Od najnovijeg do najstarijeg' }
        default { $m.FltAscT.Text = 'Sortiraj od A do Ž'; $m.FltDescT.Text = 'Sortiraj od Ž do A' }
    }
    $m.FltAsc.IsEnabled = $canSort; $m.FltDesc.IsEnabled = $canSort
    $f = Get-CerColFltOf $grid
    $active = ($null -ne $cd -and $null -ne $f -and $f.Cols.ContainsKey($cd.Path))
    $head = $(if ($null -ne $cd) { $cd.Head } else { '' })
    $m.FltClearT.Text = 'Ukloni filter iz kolone ' + [char]0x201E + $head + [char]0x201C
    Show-Visible $m.FltClear $active
    $state.HFlt.Cur = @{ Win = $win; Grid = $grid; Col = $col; Cd = $cd; Vals = $vals; Pop = $m }
    if ($null -ne $vals) {
        Show-Visible $m.FltValues $true; Show-Visible $m.FltNo $false
        $m.FltList.ItemsSource = $vals.Table.DefaultView
        $state.HFlt.Timer.Stop()
        $m.FltFind.Text = ''
        $state.HFlt.Timer.Stop()
        Update-CerHdrFltInfo
    } else {
        Show-Visible $m.FltValues $false; Show-Visible $m.FltNo $true
        $m.FltList.ItemsSource = $null
    }
    $m.Pop.PlacementTarget = $hdr
    $m.Pop.IsOpen = $true
    if ($null -ne $vals) { [void]$m.FltFind.Focus() } else { [void]$m.Root.Focus() }
}
# Klik na levak u zaglavlju. 3.45.0: filter se otvara na PUSTANJE tastera misa (kao meni na desni klik) - otvoren na pritisak,
# Popup (StaysOpen = False) bi se odmah zatvorio na pustanje van njega. Pritisak se samo "pojede" (bez sortiranja i pomjeranja
# kolone). Klik koji je upravo zatvorio filter iste kolone ga ne otvara ponovo (dugme radi kao prekidac).
function Find-CerHdrFltBtn($e) {
    $el = $e.OriginalSource
    for ($i = 0; $i -lt 6 -and $null -ne $el; $i++) {
        if ($el -is [System.Windows.Controls.Primitives.DataGridColumnHeader]) { return $null }
        if ($el -is [System.Windows.FrameworkElement] -and [string]$el.Tag -eq 'cer-flt') { return $el }
        $el = $(if ($el -is [System.Windows.Media.Visual]) { [System.Windows.Media.VisualTreeHelper]::GetParent($el) } else { [System.Windows.LogicalTreeHelper]::GetParent($el) })
    }
    return $null
}
function Invoke-CerHdrFltDown($win, $e) {
    $btn = Find-CerHdrFltBtn $e
    if ($null -eq $btn) { $state.HFlt.Down = $null; return }
    $hdr = Get-Ancestor $btn ([System.Windows.Controls.Primitives.DataGridColumnHeader])
    if ($null -eq $hdr -or $null -eq $hdr.Column) { $state.HFlt.Down = $null; return }
    $e.Handled = $true
    $again = ($null -ne $state.HFlt.LastCol -and [object]::ReferenceEquals($state.HFlt.LastCol, $hdr.Column) -and ([datetime]::Now - $state.HFlt.ClosedAt).TotalMilliseconds -lt 400)
    $state.HFlt.Down = $(if ($again) { $null } else { @{ Btn = $btn; Hdr = $hdr } })
}
function Invoke-CerHdrFltUp($win, $e) {
    $d = $state.HFlt.Down
    $state.HFlt.Down = $null
    if ($null -eq $d) { return }
    $btn = Find-CerHdrFltBtn $e
    if ($null -eq $btn -or -not [object]::ReferenceEquals($btn, $d.Btn)) { return }          # pusteno van dugmeta
    $e.Handled = $true
    $hdr = $d.Hdr
    if ($null -eq $hdr.Column) { return }
    $grid = Get-Ancestor $hdr ([System.Windows.Controls.DataGrid])
    if ($null -eq $grid) { return }
    Open-CerHdrFlt $win $grid $hdr.Column $hdr
}
