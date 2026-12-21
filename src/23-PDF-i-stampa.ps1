
# =====================================================================
#  PDF I STAMPA DOKUMENATA (narudzbenice i dokumenti): Cer IT 3.2
#  Crta se preko System.Drawing.Printing: Pregled (PrintPreviewDialog), Stampa (izbor stampaca),
#  PDF ("Microsoft Print to PDF", u fajl bez dijaloga). Zaglavlje: Podesavanja - Podaci o kompaniji.
# =====================================================================
Add-Type -AssemblyName System.Drawing
Add-Type -AssemblyName System.Windows.Forms
$PrnEn = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')

# Iznos slovima (crnogorski, kao na Pantheonovom ispisu: rijeci spojene, npr. dvijehiljadešeststošezdesetdevet)
function ConvertTo-Rijeci([long]$n) {
    if ($n -eq 0) { return 'nula' }
    $jed = @('', 'jedan', 'dva', 'tri', 'četiri', 'pet', 'šest', 'sedam', 'osam', 'devet', 'deset', 'jedanaest', 'dvanaest', 'trinaest',
             'četrnaest', 'petnaest', 'šesnaest', 'sedamnaest', 'osamnaest', 'devetnaest')
    $des = @('', '', 'dvadeset', 'trideset', 'četrdeset', 'pedeset', 'šezdeset', 'sedamdeset', 'osamdeset', 'devedeset')
    $sto = @('', 'sto', 'dvjesta', 'trista', 'četiristo', 'petsto', 'šeststo', 'sedamsto', 'osamsto', 'devetsto')
    $tri = {
        param([int]$x, [bool]$fem)
        $r = $x % 100
        $w = $(if ($r -lt 20) { $jed[$r] } else { $des[[int][Math]::Floor($r / 10)] + $jed[$r % 10] })
        if ($fem) { $w = $w -replace 'jedan$', 'jedna' -replace 'dva$', 'dvije' }
        return $sto[[int][Math]::Floor($x / 100)] + $w
    }
    $out = ''
    $mil = [long][Math]::Floor($n / 1000000); $hil = [int][Math]::Floor(($n % 1000000) / 1000); $ost = [int]($n % 1000)
    if ($mil -gt 0) { $out += $(if ($mil -eq 1) { 'milion' } else { (ConvertTo-Rijeci $mil) + 'miliona' }) }
    if ($hil -gt 0) {
        if ($hil -eq 1) { $out += 'hiljadu' }
        else {
            $w = & $tri $hil $true
            $l2 = $hil % 100; $l1 = $hil % 10
            $teen = ($l2 -ge 11 -and $l2 -le 14)
            if ($l1 -eq 1 -and -not $teen) { $w = $w -replace 'jedna$', 'jednu' }
            $out += $w + $(if ($teen) { 'hiljada' } elseif ($l1 -eq 1) { 'hiljadu' } elseif ($l1 -ge 2 -and $l1 -le 4) { 'hiljade' } else { 'hiljada' })
        }
    }
    if ($ost -gt 0) { $out += & $tri $ost $false }
    return $out
}
function ConvertTo-IznosSlovima([decimal]$v, [string]$cur) {
    $neg = $v -lt 0; $v = [Math]::Abs([Math]::Round($v, 2))
    $int = [long][Math]::Floor($v); $cents = [int][Math]::Round(($v - $int) * 100)
    return "$(if ($neg) { 'minus ' })$(ConvertTo-Rijeci $int) $cur $($cents.ToString('00'))/100"
}

# Podaci za ispis: zaglavlje, stavke, PDV po stopama. Kind: O = narudzbenica (tHE_Order), D = dokument (tHE_Move)
function Get-PrnData($conn, [string]$kind, [string]$key) {
    $o = ($kind -eq 'O')
    $hdrTbl = $(if ($o) { 'tHE_Order' } else { 'tHE_Move' }); $itTbl = $(if ($o) { 'tHE_OrderItem' } else { 'tHE_MoveItem' })
    $valid = $(if ($o) { 'h.adDateValid' } else { 'CAST(NULL AS smalldatetime)' }); $due = $(if ($o) { 'CAST(NULL AS smalldatetime)' } else { 'h.adDateDue' })
    $sql = "SET NOCOUNT ON;
SELECT h.acKeyView AS Broj, h.acDocType AS Vrsta, ISNULL(dt.acName, '') AS VrstaNaziv, h.adDate AS Datum, $valid AS Vazenje, $due AS RokPlacanja,
       ISNULL(h.acCurrency, '') AS Valuta, ISNULL(CAST(h.acNote AS nvarchar(max)), N'') AS Napomena, ISNULL(u.acSubject, '') AS Odgovorni,
       h.anForPay AS ZaPlacanje, ISNULL(s.acSubject, '') AS KupacSifra, ISNULL(s.acName2, '') AS KupacNaziv, ISNULL(s.acAddress, '') AS Adresa,
       ISNULL(s.acPost, '') AS Posta, ISNULL(pc.acName, '') AS Mjesto, ISNULL(s.acCountry, '') AS Drzava, ISNULL(ct.acISOCode, '') AS DrzavaISO,
       ISNULL(s.acRegNo, '') AS PIB, ISNULL(s.acCode, '') AS PDV, LTRIM(RTRIM(ISNULL(s.acPhone, ''))) AS Tel
FROM dbo.$hdrTbl h
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = h.acDocType
    LEFT JOIN dbo.tHE_SetSubj s ON s.acSubject = h.acReceiver
    LEFT JOIN dbo.tHE_SetPostCode pc ON pc.acPost = s.acPost
    LEFT JOIN dbo.tHE_SetCountry ct ON ct.acCountry = s.acCountry
    LEFT JOIN (SELECT x.anUserId, MIN(x.acSubject) AS acSubject FROM dbo.tPA_User x GROUP BY x.anUserId) u ON u.anUserId = h.anClerk
WHERE h.acKey = @key;
SELECT i.anNo AS Rb, i.acIdent AS Ident, ISNULL(i.acName, '') AS Naziv, i.anQty AS Kolicina, ISNULL(i.acUM, '') AS JM,
       CAST(i.anPrice AS decimal(19, 6)) AS Cijena, CAST(i.anRebate AS decimal(19, 4)) AS Rabat, CAST(i.anVAT AS decimal(19, 4)) AS PDVStopa,
       ISNULL(i.anPVValue, 0) AS Vrijednost, ISNULL(i.anPVDiscount, 0) AS Popust, ISNULL(i.anPVVATBase, 0) AS Osnovica,
       ISNULL(i.anPVVAT, 0) AS PDVIznos, ISNULL(i.anPVForPay, 0) AS ZaPlacanje, ISNULL(CAST(si.acDescr AS nvarchar(max)), N'') AS Opis
FROM dbo.$itTbl i
    LEFT JOIN dbo.tHE_SetItem si ON si.acIdent = i.acIdent
WHERE i.acKey = @key
ORDER BY i.anNo;"
    Invoke-OSql $conn $sql @{ '@key' = (New-OVarchar $key 13) } 'table' 120
    $ds = $state.ORes
    if ($ds.Tables[0].Rows.Count -eq 0) { throw "Dokument $key nije pronađen." }
    $h = $ds.Tables[0].Rows[0]
    $items = New-Object System.Collections.ArrayList
    $tax = [ordered]@{}
    $sum = @{ Vrijednost = [decimal]0; Popust = [decimal]0; Osnovica = [decimal]0; PDV = [decimal]0; ZaPlacanje = [decimal]0 }
    foreach ($r in $ds.Tables[1].Rows) {
        $qty = [decimal]$r['Kolicina']; $vat = [decimal]$r['PDVStopa']; $pay = [decimal]$r['ZaPlacanje']
        $gross = [Math]::Round([decimal]$r['Cijena'] * (1 + $vat / 100), 2)
        [void]$items.Add(@{
            Ident = ([string]$r['Ident']).Trim(); Naziv = ([string]$r['Naziv']).Trim(); Qty = $qty; JM = ([string]$r['JM']).Trim()
            Gross = $gross; Rabat = [decimal]$r['Rabat']; GrossNet = $(if ($qty -ne 0) { [Math]::Round($pay / $qty, 2) } else { [decimal]0 })
            Vat = $vat; Pay = $pay; Opis = (([string]$r['Opis']) -replace "`r`n", "`n").Trim() })
        $sum.Vrijednost += [decimal]$r['Vrijednost']; $sum.Popust += [decimal]$r['Popust']; $sum.Osnovica += [decimal]$r['Osnovica']
        $sum.PDV += [decimal]$r['PDVIznos']; $sum.ZaPlacanje += $pay
        $tk = $vat.ToString('0.##', $PrnEn)
        if (-not $tax.Contains($tk)) { $tax[$tk] = @{ Rate = $vat; Osnova = [decimal]0; PDV = [decimal]0; Vrijednost = [decimal]0 } }
        $tax[$tk].Osnova += [decimal]$r['Osnovica']; $tax[$tk].PDV += [decimal]$r['PDVIznos']; $tax[$tk].Vrijednost += $pay
    }
    $vn = ([string]$h['VrstaNaziv']).ToLower()
    $title = $(if ($vn -match 'predra') { 'Predračun' } elseif ($vn -match 'ponud') { 'Ponuda' } elseif ($vn -match 'otprem') { 'Otpremnica' }
              elseif ($vn -match 'faktur|račun|racun') { 'Račun' } elseif ($o) { 'Narudžbenica' } else { 'Dokument' })
    return @{ Kind = $kind; Key = $key; H = $h; Items = $items; Tax = $tax; Sum = $sum; Title = $title
              Cur = $(if (([string]$h['Valuta']).Trim()) { ([string]$h['Valuta']).Trim() } else { 'EUR' }) }
}

# ---------- crtanje ----------
function Split-PrnLines($g, [string]$text, $font, [double]$width) {
    $out = New-Object System.Collections.ArrayList
    $fmt = [System.Drawing.StringFormat]::GenericTypographic
    foreach ($para in ($text -split "`n")) {
        $para = $para.TrimEnd()
        if (-not $para) { [void]$out.Add(''); continue }
        $line = ''
        foreach ($word in ($para -split ' ')) {
            $try = $(if ($line) { "$line $word" } else { $word })
            if ($g.MeasureString($try, $font, 100000, $fmt).Width -le $width) { $line = $try; continue }
            if ($line) { [void]$out.Add($line) }
            $line = $word
            while ($g.MeasureString($line, $font, 100000, $fmt).Width -gt $width -and $line.Length -gt 1) {     # predugacka rijec
                $k = $line.Length - 1
                while ($k -gt 1 -and $g.MeasureString($line.Substring(0, $k), $font, 100000, $fmt).Width -gt $width) { $k-- }
                [void]$out.Add($line.Substring(0, $k)); $line = $line.Substring($k)
            }
        }
        if ($line) { [void]$out.Add($line) }
    }
    return , $out
}
function Get-PrnFonts {
    $f = 'Segoe UI'
    return @{
        N = New-Object System.Drawing.Font($f, 7.5); B = New-Object System.Drawing.Font($f, 7.5, [System.Drawing.FontStyle]::Bold)
        D = New-Object System.Drawing.Font($f, 7); S = New-Object System.Drawing.Font($f, 6.5); SB = New-Object System.Drawing.Font($f, 6.5, [System.Drawing.FontStyle]::Bold)
        H = New-Object System.Drawing.Font($f, 8, [System.Drawing.FontStyle]::Bold); T = New-Object System.Drawing.Font($f, 15, [System.Drawing.FontStyle]::Bold)
        TB = New-Object System.Drawing.Font($f, 8.5, [System.Drawing.FontStyle]::Bold)
    }
}
# Kolone tabele stavki (sirine u 1/100 inca; Naziv uzima ostatak)
function Get-PrnCols([double]$left, [double]$width) {
    $spec = @(@('Ident', 62, 'L'), @('Naziv', 0, 'L'), @('Količina', 52, 'R'), @('JM', 30, 'C'), @("Cijena sa`nPDV", 52, 'R'), @('R. %', 38, 'R'),
              @("Cijena sa`nR% i PDV", 60, 'R'), @('PDV %', 38, 'R'), @("Vrijednost sa`nPDV", 70, 'R'))
    $fixed = 0; foreach ($s in $spec) { $fixed += $s[1] }
    $x = $left; $cols = @()
    foreach ($s in $spec) {
        $w = $(if ($s[1] -gt 0) { $s[1] } else { $width - $fixed })
        $cols += @{ Head = $s[0]; X = $x; W = $w; A = $s[2] }
        $x += $w
    }
    return $cols
}
function Write-PrnText($g, [string]$s, $font, [double]$x, [double]$y, [double]$w, [string]$align = 'L', $brush = $null) {
    if ($null -eq $brush) { $brush = [System.Drawing.Brushes]::Black }
    $fmt = New-Object System.Drawing.StringFormat([System.Drawing.StringFormat]::GenericTypographic)
    $fmt.Alignment = $(switch ($align) { 'R' { 'Far' } 'C' { 'Center' } default { 'Near' } })
    $fmt.Trimming = 'EllipsisCharacter'
    $fmt.FormatFlags = $fmt.FormatFlags -bor [System.Drawing.StringFormatFlags]::NoWrap
    $g.DrawString($s, $font, $brush, (New-Object System.Drawing.RectangleF([single]$x, [single]$y, [single]$w, [single]($font.GetHeight($g) + 2))), $fmt)
}

# Vrh svake stranice: okvir sa logom i podacima kompanije, datumi, kupac, naslov. Vraca y ispod naslova.
function Write-PrnTop($g, $p, [double]$L, [double]$R, [double]$T) {
    $F = $p.F; $W = $R - $L
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(70, 70, 70), 1)
    $g.DrawRectangle($pen, [single]$L, [single]$T, [single]$W, [single]112)
    $x = $L + 12
    if ($p.Opts.Logo -and $p.Logo) {
        $img = $p.Logo
        $sc = [Math]::Min(170 / $img.Width, 86 / $img.Height)
        $iw = $img.Width * $sc; $ih = $img.Height * $sc
        $g.DrawImage($img, [single]$x, [single]($T + (112 - $ih) / 2), [single]$iw, [single]$ih)
        $x += 186
    }
    $lh = $F.H.GetHeight($g) + 1
    $colW = ($R - 12 - $x) / 2
    $y = $T + 12
    foreach ($ln in ($p.Comp.A -split "`n")) { if ($y -lt $T + 104) { Write-PrnText $g $ln $F.H $x $y $colW; $y += $lh } }
    $y = $T + 12
    $lh2 = $F.SB.GetHeight($g) + 1
    foreach ($ln in ($p.Comp.B -split "`n")) { if ($y -lt $T + 104) { Write-PrnText $g $ln $F.SB ($x + $colW + 8) $y ($colW - 8); $y += $lh2 } }
    # datumi i odgovorno lice (lijevo), kupac (desno)
    $h = $p.D.H
    $y = $T + 124
    $rows = @(, @('Datum', $(if ($h['Datum'] -is [datetime]) { $h['Datum'].ToString('dd.MM.yyyy') } else { '' })))
    if ($h['Vazenje'] -is [datetime]) { $rows += , @('Važenje', $h['Vazenje'].ToString('dd.MM.yyyy')) }
    if ($h['RokPlacanja'] -is [datetime]) { $rows += , @('Valuta plaćanja', $h['RokPlacanja'].ToString('dd.MM.yyyy')) }
    foreach ($rw in $rows) { Write-PrnText $g $rw[0] $F.SB $L $y 70; Write-PrnText $g $rw[1] $F.N ($L + 72) $y 120; $y += 17 }
    if (([string]$h['Odgovorni']).Trim()) { $y += 14; Write-PrnText $g 'Odgovorno lice' $F.SB $L $y 70; Write-PrnText $g ([string]$h['Odgovorni']).Trim() $F.N ($L + 72) $y 200 }
    $bx = $L + $W * 0.6; $bw = $W * 0.4
    Write-PrnText $g 'Naručilac:' $F.S $bx ($T + 118) 100 'L' ([System.Drawing.Brushes]::DimGray)
    $g.DrawRectangle($pen, [single]$bx, [single]($T + 128), [single]$bw, [single]86)
    $cy = $T + 131
    $pcode = (@(([string]$h['DrzavaISO']).Trim(), ([string]$h['Posta']).Trim()) | Where-Object { $_ }) -join '-'
    $place = (@($pcode, ([string]$h['Mjesto']).Trim()) | Where-Object { $_ }) -join '   '
    foreach ($ln in @(([string]$h['KupacNaziv']).Trim(), ([string]$h['Adresa']).Trim(), $place,
                      $(if (([string]$h['PIB']).Trim()) { 'PIB: ' + ([string]$h['PIB']).Trim() }), $(if (([string]$h['PDV']).Trim()) { 'PDV: ' + ([string]$h['PDV']).Trim() }),
                      $(if (([string]$h['Tel']).Trim()) { 'Tel: ' + ([string]$h['Tel']).Trim() }))) {
        if ($ln) { Write-PrnText $g $ln $F.N ($bx + 4) $cy ($bw - 8); $cy += 13.5 }
    }
    # naslov
    $ty = $T + 196
    $tt = "$($p.Opts.Title) $(([string]$h['Broj']).Trim())"
    $g.DrawString($tt, $F.T, [System.Drawing.Brushes]::Black, [single]$L, [single]$ty)
    $tw = $g.MeasureString($tt, $F.T).Width
    $g.FillRectangle([System.Drawing.Brushes]::Black, [single]$L, [single]($ty + $F.T.GetHeight($g) + 2), [single]([Math]::Min($tw, $W * 0.55)), [single]4)
    return $ty + $F.T.GetHeight($g) + 16
}
function Write-PrnTableHead($g, $p, [double]$y) {
    $F = $p.F
    $h = 2 * $F.SB.GetHeight($g) + 6
    $g.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(225, 225, 225))), [single]$p.L, [single]$y, [single]($p.R - $p.L), [single]$h)
    foreach ($c in $p.Cols) {
        $parts = $c.Head -split "`n"
        $yy = $y + 3 + $(if ($parts.Count -eq 1) { $F.SB.GetHeight($g) / 2 } else { 0 })
        foreach ($pt in $parts) { Write-PrnText $g $pt $F.SB ($c.X + 2) $yy ($c.W - 4) $(if ($c.A -eq 'L') { 'C' } else { $c.A }); $yy += $F.SB.GetHeight($g) }
    }
    return $y + $h + 6
}
function Write-PrnFooter($g, $p, $e) {
    $y = $e.PageBounds.Height - 42
    Write-PrnText $g "Strana  $($p.Page)/$([Math]::Max($p.Total, $p.Page))" $p.F.SB $p.L $y ($p.R - $p.L) 'C'
}

# Jedna stranica (poziva je PrintDocument): stavke se prelamaju preko stranica, opis moze preci na sljedecu
function Invoke-PrnPage($e) {
    if ($state.Prn.D.Kind -eq 'P') { Invoke-PrnPagePopis $e; return }
    $p = $state.Prn
    $g = $e.Graphics
    $g.PageUnit = [System.Drawing.GraphicsUnit]::Display
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    $p.L = 40; $p.R = $e.PageBounds.Width - 40
    $bottom = $e.PageBounds.Height - 60
    if (-not $p.Cols) { $p.Cols = Get-PrnCols $p.L ($p.R - $p.L) }
    $F = $p.F
    $nc = $p.Cols[1]
    $p.DescW = $nc.W + $p.Cols[2].W + $p.Cols[3].W + $p.Cols[4].W - 10
    if (-not $p.Wrapped) {                      # prelom naziva i opisa (jednom po prolazu)
        foreach ($it in $p.D.Items) {
            $it.NameLines = Split-PrnLines $g $it.Naziv $F.N ($nc.W - 6)
            $it.DescLines = $(if ($p.Opts.Opis -and $it.Opis) { Split-PrnLines $g $it.Opis $F.D $p.DescW } else { @() })
        }
        $p.NoteLines = $(if ($p.Opts.Note.Trim()) { Split-PrnLines $g (($p.Opts.Note -replace "`r`n", "`n").Trim()) $F.N ($p.R - $p.L) } else { @() })
        $p.Wrapped = $true
    }
    $p.Page++
    $y = Write-PrnTop $g $p $p.L $p.R 36
    $y = Write-PrnTableHead $g $p $y
    $startY = $y
    $lhN = $F.N.GetHeight($g) + 1; $lhD = $F.D.GetHeight($g) + 0.5
    $num = { param($v, [int]$d) ([decimal]$v).ToString("N$d", $PrnEn) }
    while ($p.Row -lt $p.D.Items.Count) {
        $it = $p.D.Items[$p.Row]
        if ($p.Line -lt 0) {
            $nh = [Math]::Max(1, $it.NameLines.Count) * $lhN
            if ($y + $nh + $(if ($it.DescLines.Count) { $lhD } else { 0 }) -gt $bottom -and $y -gt $startY) { $e.HasMorePages = $true; Write-PrnFooter $g $p $e; return }
            $c = $p.Cols
            Write-PrnText $g $it.Ident $F.N ($c[0].X + 2) $y ($c[0].W - 4)
            $yy = $y; foreach ($ln in $it.NameLines) { Write-PrnText $g $ln $F.N ($c[1].X + 2) $yy ($c[1].W - 4); $yy += $lhN }
            Write-PrnText $g (& $num $it.Qty 2) $F.N ($c[2].X) $y ($c[2].W - 4) 'R'
            Write-PrnText $g $it.JM $F.N ($c[3].X) $y ($c[3].W) 'C'
            Write-PrnText $g (& $num $it.Gross 2) $F.N ($c[4].X) $y ($c[4].W - 4) 'R'
            Write-PrnText $g (& $num $it.Rabat 2) $F.N ($c[5].X) $y ($c[5].W - 4) 'R'
            Write-PrnText $g (& $num $it.GrossNet 2) $F.N ($c[6].X) $y ($c[6].W - 4) 'R'
            Write-PrnText $g (& $num $it.Vat 2) $F.N ($c[7].X) $y ($c[7].W - 4) 'R'
            Write-PrnText $g (& $num $it.Pay 2) $F.N ($c[8].X) $y ($c[8].W - 4) 'R'
            $y += $nh + 2
            $p.Line = 0
        }
        while ($p.Line -lt $it.DescLines.Count) {
            if ($y + $lhD -gt $bottom -and $y -gt $startY) { $e.HasMorePages = $true; Write-PrnFooter $g $p $e; return }
            Write-PrnText $g $it.DescLines[$p.Line] $F.D ($nc.X + 6) $y $p.DescW 'L' ([System.Drawing.Brushes]::Black)
            $y += $lhD; $p.Line++
        }
        $y += $(if ($it.DescLines.Count) { 12 } else { 5 })
        $p.Row++; $p.Line = -1
    }
    # rekapitulacija (na zadnjoj stranici; ako nema mjesta - nova stranica)
    $need = 150 + 16 * $p.D.Tax.Count + 14 * @($p.NoteLines).Count
    if (-not $p.TotalsDone) {
        if ($y + $need -gt $bottom -and $y -gt $startY) { $e.HasMorePages = $true; Write-PrnFooter $g $p $e; return }
        $y = Write-PrnTotals $g $p $y
        $p.TotalsDone = $true
    }
    Write-PrnFooter $g $p $e
    $e.HasMorePages = $false
}
function Write-PrnTotals($g, $p, [double]$y) {
    $F = $p.F; $L = $p.L; $R = $p.R; $W = $R - $L; $s = $p.D.Sum; $cur = $p.D.Cur
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(150, 150, 150), 0.7)
    $y += 6
    $g.DrawLine($pen, [single]$L, [single]$y, [single]$R, [single]$y)
    $y += 8
    $bx = $L + $W * 0.62; $bw = $W * 0.38
    $rows = @(@('Ukupno', $s.Vrijednost), @('Popust', $s.Popust), @('Vrijednost sa popustom bez PDV', $s.Osnovica), @('PDV', $s.PDV))
    $ty = $y
    foreach ($rw in $rows) {
        Write-PrnText $g $rw[0] $F.SB ($bx + 4) $ty ($bw * 0.62)
        Write-PrnText $g (([decimal]$rw[1]).ToString('N2', $PrnEn)) $F.B ($bx + $bw * 0.6) $ty ($bw * 0.4 - 4) 'R'
        $ty += 15
    }
    $g.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(232, 232, 232))), [single]$bx, [single]($ty + 2), [single]$bw, [single]18)
    Write-PrnText $g "Za plaćanje   $cur" $F.TB ($bx + 4) ($ty + 4) ($bw * 0.6)
    Write-PrnText $g ($s.ZaPlacanje.ToString('N2', $PrnEn)) $F.TB ($bx + $bw * 0.55) ($ty + 4) ($bw * 0.45 - 4) 'R'
    # lijevo: PIB kupca i iznos slovima
    $ly = $y
    if (([string]$p.D.H['PDV']).Trim()) { Write-PrnText $g 'PDV' $F.SB $L $ly 60; Write-PrnText $g ([string]$p.D.H['PDV']).Trim() $F.N ($L + 64) $ly 200; $ly += 16 }
    Write-PrnText $g 'Slovima' $F.SB $L $ly 60
    $words = Split-PrnLines $g (ConvertTo-IznosSlovima $s.ZaPlacanje $cur) $F.N ($W * 0.6 - 70)
    foreach ($wl in $words) { Write-PrnText $g $wl $F.N ($L + 64) $ly ($W * 0.6 - 70); $ly += 12 }
    $y = [Math]::Max($ty + 26, $ly) + 12
    # poreske stope
    $g.FillRectangle((New-Object System.Drawing.SolidBrush([System.Drawing.Color]::FromArgb(225, 225, 225))), [single]$L, [single]$y, [single]$W, [single]14)
    Write-PrnText $g 'PORESKE STOPE' $F.SB ($L + 4) ($y + 2) 200
    Write-PrnText $g 'Osnova' $F.SB ($L + $W * 0.55) ($y + 2) ($W * 0.13) 'R'
    Write-PrnText $g 'PDV' $F.SB ($L + $W * 0.68) ($y + 2) ($W * 0.13) 'R'
    Write-PrnText $g 'Vrijednost' $F.SB ($L + $W * 0.81) ($y + 2) ($W * 0.19 - 4) 'R'
    $y += 16
    foreach ($k in $p.D.Tax.Keys) {
        $tx = $p.D.Tax[$k]
        $lbl = $(if ($tx.Rate -eq 0) { 'Promet oslobođen PDV-a (0%)' } elseif ($tx.Rate -ge 20) { "Promet proizvoda po opštoj stopi $k%" } else { "Promet po sniženoj stopi $k%" })
        Write-PrnText $g $lbl $F.N ($L + 4) $y ($W * 0.5)
        Write-PrnText $g ($tx.Osnova.ToString('N2', $PrnEn)) $F.N ($L + $W * 0.55) $y ($W * 0.13) 'R'
        Write-PrnText $g ($tx.PDV.ToString('N2', $PrnEn)) $F.N ($L + $W * 0.68) $y ($W * 0.13) 'R'
        Write-PrnText $g ($tx.Vrijednost.ToString('N2', $PrnEn)) $F.N ($L + $W * 0.81) $y ($W * 0.19 - 4) 'R'
        $y += 15
    }
    $y += 20
    foreach ($ln in $p.NoteLines) { Write-PrnText $g $ln $F.N $L $y $W; $y += 13 }
    if (@($p.NoteLines).Count) { $y += 16 }
    Write-PrnText $g 'U nalogu za plaćanje navedite poziv na broj' $F.N $L $y $W; $y += 13
    Write-PrnText $g (([string]$p.D.H['Broj']).Trim()) $F.N $L $y $W
    return $y + 14
}

# Stanje ispisa za jedan prolaz (BeginPrint); broj stranica se zna iz probnog prolaza
function Reset-PrnState {
    $p = $state.Prn
    $p.Page = 0; $p.Row = 0; $p.Line = -1; $p.TotalsDone = $false; $p.Wrapped = $false; $p.Cols = $null
}
function New-PrnDocument([string]$printer) {
    $pd = New-Object System.Drawing.Printing.PrintDocument
    if ($printer) { $pd.PrinterSettings.PrinterName = $printer }
    $a4 = @($pd.PrinterSettings.PaperSizes | Where-Object { $_.Kind -eq [System.Drawing.Printing.PaperKind]::A4 }) | Select-Object -First 1
    if ($a4) { $pd.DefaultPageSettings.PaperSize = $a4 }
    $pd.DefaultPageSettings.Landscape = ($state.Prn.D.Kind -eq 'P')          # popis: pejzaz (13 kolona)
    $pd.DocumentName = "$($state.Prn.Opts.Title) $(([string]$state.Prn.D.H['Broj']).Trim())"
    $pd.add_BeginPrint({ Reset-PrnState })
    $pd.add_PrintPage({ param($s, $e) Invoke-PrnPage $e })
    return $pd
}
# Probni prolaz (bez izlaza) - broj stranica za "Strana i/n"
function Update-PrnPageCount($pd) {
    $old = $pd.PrintController
    $pd.PrintController = New-Object System.Drawing.Printing.PreviewPrintController
    $state.Prn.Total = 0
    $pd.Print()
    $state.Prn.Total = $state.Prn.Page
    $pd.PrintController = New-Object System.Drawing.Printing.StandardPrintController
}
function Initialize-PrnState($data, $opts) {
    if ($data.Kind -eq 'P') {             # popis: po izboru samo stavke sa razlikom (zbirovi ostaju za sve stavke)
        $sel = New-Object System.Collections.ArrayList
        foreach ($it in $data.AllItems) { if (-not $opts.Diff -or [double]$it.Razlika -ne 0) { [void]$sel.Add($it) } }
        $data.Items = $sel
    }
    # zaglavlje: iz Pantheona (kao na racunima); rezervno iz config.ini ako se iz Pantheona ne moze procitati
    $db = $state.PrnCompDb
    $useDb = ($db -and ($db.A -or $db.B))
    $comp = $(if ($useDb) { @{ A = $db.A; B = $db.B } } else { $state.Company })
    $logo = $null
    if ($opts.Logo) {
        $bytes = $null
        if ($useDb -and $db.Logo) { $bytes = $db.Logo }
        elseif ($state.Company.Logo -and (Test-Path -LiteralPath $state.Company.Logo)) { try { $bytes = [IO.File]::ReadAllBytes($state.Company.Logo) } catch { } }
        if ($bytes) { try { $logo = [System.Drawing.Image]::FromStream((New-Object IO.MemoryStream(, [byte[]]$bytes))) } catch { $logo = $null } }
    }
    $state.Prn = @{ D = $data; Opts = $opts; F = (Get-PrnFonts); Logo = $logo; Comp = $comp; Total = 0; NoteLines = @(); DescW = 300 }
    Reset-PrnState
}


# ---------- PDF / stampa: popis (inventar) ----------
# Podaci popisa: zaglavlje (skladiste, odjeljenje, status, zapisnik, popis, odgovorna osoba, referent) i stavke
# (inventar, stanje, razlika, cijena za vrijednost, prodajna i MP cijena, vrijednost skladista, rezervisano, slobodne zalihe)
function Get-PrnDataPopis($conn, [string]$key) {
    $sql = "SET NOCOUNT ON;
SELECT m.acKeyView AS Broj, m.acDocType AS Vrsta, ISNULL(dt.acName, '') AS VrstaNaziv, m.adDate AS Datum, ISNULL(m.acVerifyStatus, '') AS Status,
       ISNULL(m.acIssuer, '') AS Skladiste, ISNULL(sk.acName2, '') AS SkladisteNaziv, ISNULL(m.acDept, '') AS Odjeljenje,
       ISNULL(m.acDoc1, '') AS Zapisnik, m.adDateDoc1 AS ZapisnikDatum, ISNULL(m.acDoc2, '') AS Popis, m.adDateDoc2 AS PopisDatum,
       ISNULL(u.acSubject, '') AS Odgovorni, ISNULL(rf.acSubject, '') AS Referent, ISNULL(CAST(m.acNote AS nvarchar(max)), N'') AS Napomena
FROM dbo.tHE_Move m
    LEFT JOIN dbo.tPA_SetDocType dt ON dt.acDocType = m.acDocType
    LEFT JOIN dbo.tHE_SetSubj sk ON sk.acSubject = m.acIssuer
    LEFT JOIN (SELECT x.anUserId, MIN(x.acSubject) AS acSubject FROM dbo.tPA_User x GROUP BY x.anUserId) u ON u.anUserId = m.anClerk
    LEFT JOIN (SELECT x.anUserId, MIN(x.acSubject) AS acSubject FROM dbo.tPA_User x GROUP BY x.anUserId) rf ON rf.anUserId = m.anNoteClerk
WHERE m.acKey = @key;
SELECT mi.anNo AS Rb, mi.acIdent AS Ident, ISNULL(mi.acName, '') AS Naziv, ISNULL(mi.acUM, '') AS JM,
       CAST(mi.anQty AS float) AS Inventar, CAST(ISNULL(mi.anStockQty, 0) AS float) AS Stanje,
       CAST(mi.anQty - ISNULL(mi.anStockQty, 0) AS float) AS Razlika, CAST(mi.anStockPrice AS float) AS CijenaVrij,
       CAST(mi.anSalePrice AS float) AS ProdajnaC, CAST(mi.anRTPrice AS float) AS MPC, CAST(ISNULL(mi.anStockValue, 0) AS float) AS VrijSkl,
       CAST(ISNULL(mi.anReserved, 0) AS float) AS Rezerv, CAST(ISNULL(mi.anStockQty, 0) - ISNULL(mi.anReserved, 0) AS float) AS Slobodne
FROM dbo.tHE_MoveItem mi
WHERE mi.acKey = @key
ORDER BY mi.anNo;"
    Invoke-OSql $conn $sql @{ '@key' = (New-OVarchar $key 13) } 'table' 120
    $ds = $state.ORes
    if ($ds.Tables[0].Rows.Count -eq 0) { throw "Dokument $key nije pronađen." }
    $items = New-Object System.Collections.ArrayList
    $tot = @{ MPC = 0.0; PC = 0.0; Uk = 0.0; Inv = 0.0 }
    foreach ($r in $ds.Tables[1].Rows) {
        $it = @{}
        foreach ($c in @('Rb', 'Ident', 'Naziv', 'JM')) { $it[$c] = ([string]$r[$c]).Trim() }
        foreach ($c in @('Inventar', 'Stanje', 'Razlika', 'CijenaVrij', 'ProdajnaC', 'MPC', 'VrijSkl', 'Rezerv', 'Slobodne')) { $it[$c] = [double]$r[$c] }
        $tot.MPC += $it.Razlika * $it.MPC; $tot.PC += $it.Razlika * $it.ProdajnaC; $tot.Uk += $it.Razlika * $it.CijenaVrij; $tot.Inv += $it.Inventar * $it.CijenaVrij
        [void]$items.Add($it)
    }
    return @{ Kind = 'P'; Key = $key; H = $ds.Tables[0].Rows[0]; Items = $items; AllItems = $items; Tot = $tot; Title = 'Popis'; Cur = 'EUR'
              Sum = @{ ZaPlacanje = [decimal]$tot.Uk } }
}
function Get-PrnColsPopis([double]$left, [double]$width) {
    $spec = @(@('Poz.', 32, 'R', 'Rb', -1), @('Ident', 58, 'L', 'Ident', -1), @('Naziv', 0, 'L', 'Naziv', -1), @('JM', 28, 'C', 'JM', -1),
              @('Inventar', 58, 'R', 'Inventar', 3), @('Stanje', 58, 'R', 'Stanje', 3), @('Razlika', 58, 'R', 'Razlika', 3),
              @("Cijena za`nvrijed.", 60, 'R', 'CijenaVrij', 4), @("Prodajna`ncijena", 60, 'R', 'ProdajnaC', 4), @('MP cijena', 58, 'R', 'MPC', 4),
              @("Vrijednost`nskladišta", 66, 'R', 'VrijSkl', 4), @("Rezervisana`nkoličina", 64, 'R', 'Rezerv', 3), @("Slobodne`nzalihe", 58, 'R', 'Slobodne', 3))
    $fixed = 0; foreach ($s in $spec) { $fixed += $s[1] }
    $x = $left; $cols = @()
    foreach ($s in $spec) {
        $w = $(if ($s[1] -gt 0) { $s[1] } else { $width - $fixed })
        $cols += @{ Head = $s[0]; X = $x; W = $w; A = $s[2]; Key = $s[3]; Dec = $s[4] }
        $x += $w
    }
    return $cols
}
# Vrh stranice popisa: firma, podaci popisa (lijevo), skladiste (okvir desno), naslov
function Write-PrnTopPopis($g, $p, [double]$L, [double]$R, [double]$T) {
    $F = $p.F; $W = $R - $L; $h = $p.D.H
    $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(70, 70, 70), 1)
    $g.DrawRectangle($pen, [single]$L, [single]$T, [single]$W, [single]100)
    $x = $L + 12
    if ($p.Opts.Logo -and $p.Logo) {
        $img = $p.Logo; $sc = [Math]::Min(170 / $img.Width, 76 / $img.Height)
        $g.DrawImage($img, [single]$x, [single]($T + (100 - $img.Height * $sc) / 2), [single]($img.Width * $sc), [single]($img.Height * $sc))
        $x += 186
    }
    $colW = ($R - 12 - $x) / 2
    $y = $T + 10; $lh = $F.H.GetHeight($g) + 1
    foreach ($ln in ($p.Comp.A -split "`n")) { if ($y -lt $T + 92) { Write-PrnText $g $ln $F.H $x $y $colW; $y += $lh } }
    $y = $T + 10; $lh2 = $F.SB.GetHeight($g) + 1
    foreach ($ln in ($p.Comp.B -split "`n")) { if ($y -lt $T + 92) { Write-PrnText $g $ln $F.SB ($x + $colW + 8) $y ($colW - 8); $y += $lh2 } }
    $dt = { param($v) if ($v -is [datetime]) { $v.ToString('dd.MM.yyyy') } else { '' } }
    $st = ([string]$h['Status']).Trim()
    $rows = @(@('Datum', (& $dt $h['Datum'])), @('Status', $(if ($st -eq 'P') { 'Potvrđen - P' } elseif ($st) { "Nepotvrđen - $st" } else { '' })),
              @('Zapisnik', ((@(([string]$h['Zapisnik']).Trim(), (& $dt $h['ZapisnikDatum'])) | Where-Object { $_ }) -join '   ')),
              @('Popis', ((@(([string]$h['Popis']).Trim(), (& $dt $h['PopisDatum'])) | Where-Object { $_ }) -join '   ')))
    $y = $T + 112
    foreach ($rw in $rows) { Write-PrnText $g $rw[0] $F.SB $L $y 70; Write-PrnText $g $rw[1] $F.N ($L + 72) $y 260; $y += 15 }
    $bx = $L + $W * 0.55; $bw = $W * 0.45
    Write-PrnText $g 'Skladište:' $F.S $bx ($T + 104) 100 'L' ([System.Drawing.Brushes]::DimGray)
    $g.DrawRectangle($pen, [single]$bx, [single]($T + 114), [single]$bw, [single]62)
    $cy = $T + 117
    foreach ($ln in @(((@(([string]$h['Skladiste']).Trim(), ([string]$h['SkladisteNaziv']).Trim()) | Where-Object { $_ }) -join '  -  '),
                      $(if (([string]$h['Odjeljenje']).Trim()) { 'Odjeljenje: ' + ([string]$h['Odjeljenje']).Trim() }),
                      $(if (([string]$h['Odgovorni']).Trim()) { 'Odgovorna osoba: ' + ([string]$h['Odgovorni']).Trim() }),
                      $(if (([string]$h['Referent']).Trim()) { 'Referent: ' + ([string]$h['Referent']).Trim() }))) {
        if ($ln) { Write-PrnText $g $ln $F.N ($bx + 4) $cy ($bw - 8); $cy += 13.5 }
    }
    $ty = $T + 184
    $tt = "$($p.Opts.Title) $(([string]$h['Broj']).Trim())"
    $g.DrawString($tt, $F.T, [System.Drawing.Brushes]::Black, [single]$L, [single]$ty)
    $tw = $g.MeasureString($tt, $F.T).Width
    $g.FillRectangle([System.Drawing.Brushes]::Black, [single]$L, [single]($ty + $F.T.GetHeight($g) + 2), [single]([Math]::Min($tw, $W * 0.5)), [single]4)
    return $ty + $F.T.GetHeight($g) + 16
}
function Invoke-PrnPagePopis($e) {
    $p = $state.Prn
    $g = $e.Graphics
    $g.PageUnit = [System.Drawing.GraphicsUnit]::Display
    $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
    $p.L = 36; $p.R = $e.PageBounds.Width - 36
    $bottom = $e.PageBounds.Height - 55
    if (-not $p.Cols) { $p.Cols = Get-PrnColsPopis $p.L ($p.R - $p.L) }
    $F = $p.F
    $nc = $p.Cols[2]
    if (-not $p.Wrapped) {
        foreach ($it in $p.D.Items) { $it.NameLines = Split-PrnLines $g $it.Naziv $F.N ($nc.W - 6) }
        $p.NoteLines = $(if ($p.Opts.Note.Trim()) { Split-PrnLines $g (($p.Opts.Note -replace "`r`n", "`n").Trim()) $F.N ($p.R - $p.L) } else { @() })
        $p.Wrapped = $true
    }
    $p.Page++
    $y = Write-PrnTopPopis $g $p $p.L $p.R 30
    $y = Write-PrnTableHead $g $p $y
    $startY = $y
    $lhN = $F.N.GetHeight($g) + 1
    $grid = New-Object System.Drawing.Pen([System.Drawing.Color]::FromArgb(225, 225, 225), 0.5)
    while ($p.Row -lt $p.D.Items.Count) {
        $it = $p.D.Items[$p.Row]
        $nh = [Math]::Max(1, $it.NameLines.Count) * $lhN
        if ($y + $nh -gt $bottom -and $y -gt $startY) { $e.HasMorePages = $true; Write-PrnFooter $g $p $e; return }
        foreach ($c in $p.Cols) {
            if ($c.Key -eq 'Naziv') { $yy = $y; foreach ($ln in $it.NameLines) { Write-PrnText $g $ln $F.N ($c.X + 2) $yy ($c.W - 4); $yy += $lhN }; continue }
            $v = $it[$c.Key]
            $s = $(if ($c.Dec -ge 0) { ([double]$v).ToString("N$($c.Dec)", $PrnEn) } else { [string]$v })
            $br = $(if ($c.Key -eq 'Razlika' -and [double]$v -lt 0) { [System.Drawing.Brushes]::Firebrick } else { [System.Drawing.Brushes]::Black })
            Write-PrnText $g $s $F.N ($c.X + 2) $y ($c.W - 4) $c.A $br
        }
        $y += $nh + 3
        $g.DrawLine($grid, [single]$p.L, [single]($y - 1.5), [single]$p.R, [single]($y - 1.5))
        $p.Row++
    }
    $need = 150 + 14 * @($p.NoteLines).Count
    if (-not $p.TotalsDone) {
        if ($y + $need -gt $bottom -and $y -gt $startY) { $e.HasMorePages = $true; Write-PrnFooter $g $p $e; return }
        # rekapitulacija popisa (iz svih stavki dokumenta)
        $t = $p.D.Tot; $W = $p.R - $p.L
        $y += 8
        $bx = $p.L + $W * 0.62; $bw = $W * 0.38
        foreach ($rw in @(@('Ukupna MPC (razlika x MP cijena)', $t.MPC), @('Ukupna PC (razlika x prodajna cijena)', $t.PC),
                          @('Ukupno (razlika x cijena za vrijednost)', $t.Uk), @('Inventar vrijednost', $t.Inv))) {
            Write-PrnText $g $rw[0] $F.SB ($bx + 4) $y ($bw * 0.68)
            Write-PrnText $g (([double]$rw[1]).ToString('N2', $PrnEn)) $F.B ($bx + $bw * 0.66) $y ($bw * 0.34 - 4) 'R' $(if ([double]$rw[1] -lt 0) { [System.Drawing.Brushes]::Firebrick } else { [System.Drawing.Brushes]::Black })
            $y += 16
        }
        if ($p.D.Items.Count -ne $p.D.AllItems.Count) { Write-PrnText $g "Prikazano $($p.D.Items.Count) od $($p.D.AllItems.Count) stavki (samo stavke sa razlikom); zbirovi su za sve stavke." $F.S $p.L ($y - 60) ($W * 0.6) }
        $y += 12
        foreach ($ln in $p.NoteLines) { Write-PrnText $g $ln $F.N $p.L $y $W; $y += 13 }
        $y += 28
        $pen = New-Object System.Drawing.Pen([System.Drawing.Color]::Black, 0.7)
        $sw = $W / 4 - 20
        $labels = @('Popisna komisija', '', '', 'Odgovorna osoba')
        for ($i = 0; $i -lt 4; $i++) {
            $sx = $p.L + $i * ($W / 4)
            $g.DrawLine($pen, [single]$sx, [single]($y + 14), [single]($sx + $sw), [single]($y + 14))
            if ($labels[$i]) { Write-PrnText $g $labels[$i] $F.S $sx ($y + 18) $sw 'C' }
        }
        $p.TotalsDone = $true
    }
    Write-PrnFooter $g $p $e
    $e.HasMorePages = $false
}

# Zaglavlje iz Pantheona (tekstovi za ispis i logo kompanije), isto kao na Pantheonovim racunima; kes po server / baza
function Get-PrnCompanyDb($conn) {
    $key = "$($conn.Server)|$($conn.Database)"
    if ($state.PrnCompDb -and $state.PrnCompDb.Key -eq $key) { return $state.PrnCompDb }
    try {
        Invoke-OSql $conn 'SET NOCOUNT ON; SELECT TOP 1 CAST(acCompanyPrtTextA AS varchar(max)) AS A, CAST(acCompanyPrtTextB AS varchar(max)) AS B, acCompanyImage AS Logo FROM dbo.tPA_SysParam;' @{} 'table' 60
        $r = $state.ORes.Tables[0].Rows[0]
        $state.PrnCompDb = @{ Key = $key; A = (ConvertFrom-PrnRtf $r['A']); B = (ConvertFrom-PrnRtf $r['B']); Logo = (Get-ByteArray $r['Logo']) }
    } catch { $state.PrnCompDb = $null }
    return $state.PrnCompDb
}

# ---------- prozor: PDF i stampa ----------
function Show-PrnDialog {
    $d = $state.Doc
    if ($null -eq $d) { return }
    try { $data = $(if ($d.Pop) { Get-PrnDataPopis $d.Conn $d.Key } else { Get-PrnData $d.Conn $d.Kind $d.Key }) }
    catch { Set-Msg $d.Status ('Podaci za ispis se ne mogu učitati: ' + $_.Exception.Message) 'err'; return }
    $w = New-WpfWindow $prnXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $d.Win)
    $x = @{ Win = $w; Data = $data }
    foreach ($n in @('PrnTitle', 'PrnNote', 'PrnDesc', 'PrnLogo', 'PrnOpen', 'PrnInfo', 'PrnStatus', 'PrnPreview', 'PrnPrint', 'PrnPdf', 'PrnCompHint')) { $x[$n] = $w.FindName($n) }
    $state.PrnDlg = $x
    $x.PrnTitle.Text = $data.Title
    $x.PrnNote.Text = ([string]$data.H['Napomena']).Trim()
    $x.PrnDesc.IsChecked = $true
    $cdb = Get-PrnCompanyDb $d.Conn
    $x.PrnLogo.IsChecked = [bool](($cdb -and $cdb.Logo) -or $state.Company.Logo)
    $x.PrnOpen.IsChecked = $true
    $x.PrnInfo.Text = $(if ($data.Kind -eq 'P') {
        "$(([string]$data.H['Broj']).Trim())  ·  $(([string]$data.H['VrstaNaziv']).Trim())  ·  $($data.AllItems.Count) stavki  ·  ukupno (razlika × cijena za vrijed.) $($data.Tot.Uk.ToString('N2', $PrnEn))"
    } else {
        "$(([string]$data.H['Broj']).Trim())  ·  $(([string]$data.H['VrstaNaziv']).Trim())  ·  $($data.Items.Count) stavki  ·  za plaćanje $($data.Sum.ZaPlacanje.ToString('N2', $PrnEn)) $($data.Cur)"
    })
    if ($data.Kind -eq 'P') { $x.PrnDesc.Content = 'Samo stavke sa razlikom (inventar ≠ stanje)'; $x.PrnDesc.IsChecked = $false }
    $hasComp = (($cdb -and ($cdb.A -or $cdb.B)) -or $state.Company.A.Trim() -or $state.Company.B.Trim())
    Show-Visible $x.PrnCompHint (-not $hasComp)
    $x.PrnPreview.Add_Click({ Invoke-PrnAction 'preview' })
    $x.PrnPrint.Add_Click({ Invoke-PrnAction 'print' })
    $x.PrnPdf.Add_Click({ Invoke-PrnAction 'pdf' })
    [void]$w.ShowDialog()
    $state.PrnDlg = $null
}
function Get-PrnOpts {
    $x = $state.PrnDlg
    return @{ Title = $(if ($x.PrnTitle.Text.Trim()) { $x.PrnTitle.Text.Trim() } else { $x.Data.Title }); Note = $x.PrnNote.Text
              Opis = ($x.PrnDesc.IsChecked -eq $true); Logo = ($x.PrnLogo.IsChecked -eq $true); Diff = ($x.PrnDesc.IsChecked -eq $true) }
}
function Invoke-PrnAction([string]$mode) {
    $x = $state.PrnDlg
    $opts = Get-PrnOpts
    Initialize-PrnState $x.Data $opts
    $num = ([string]$x.Data.H['Broj']).Trim()
    try {
        switch ($mode) {
            'preview' {
                $pd = New-PrnDocument ''
                Update-PrnPageCount $pd
                $dlg = New-Object System.Windows.Forms.PrintPreviewDialog
                $dlg.Document = $pd; $dlg.Width = 1100; $dlg.Height = 900; $dlg.StartPosition = 'CenterScreen'
                $dlg.Text = "Cer IT - pregled: $($opts.Title) $num"
                $dlg.PrintPreviewControl.Zoom = 1.0
                [void]$dlg.ShowDialog()
                Set-Msg $x.PrnStatus "Pregled: $($state.Prn.Total) stranica." 'muted'
            }
            'print' {
                $pd = New-PrnDocument ''
                $pdlg = New-Object System.Windows.Forms.PrintDialog
                $pdlg.Document = $pd; $pdlg.UseEXDialog = $true; $pdlg.AllowSomePages = $false
                if ($pdlg.ShowDialog() -ne [System.Windows.Forms.DialogResult]::OK) { return }
                Update-PrnPageCount $pd
                $pd.Print()
                Write-AuditLog "STAMPA  $($opts.Title) $num -> $($pd.PrinterSettings.PrinterName) ($($state.Prn.Total) str.)"
                Set-Msg $x.PrnStatus "Poslato na štampač $($pd.PrinterSettings.PrinterName) ($($state.Prn.Total) stranica)." 'ok'
            }
            'pdf' {
                $pdfPrinter = 'Microsoft Print to PDF'
                if (-not ([System.Drawing.Printing.PrinterSettings]::InstalledPrinters -contains $pdfPrinter)) {
                    Set-Msg $x.PrnStatus "Na računaru nije instaliran '$pdfPrinter' (Windows: Uključi ili isključi Windows funkcije)." 'err'; return
                }
                $sfd = New-Object Microsoft.Win32.SaveFileDialog
                $sfd.Filter = 'PDF dokument (*.pdf)|*.pdf'
                $sfd.FileName = (("$($opts.Title)_$num") -replace '[\\/:\*\?"<>\|]', '_' -replace '\s+', '_') + '.pdf'
                $dir = [string]$state.IniSaved['Kompanija/PdfFolder']
                if ($dir -and (Test-Path -LiteralPath $dir)) { $sfd.InitialDirectory = $dir } else { $sfd.InitialDirectory = [Environment]::GetFolderPath('MyDocuments') }
                if (-not $sfd.ShowDialog($x.Win)) { return }
                $path = $sfd.FileName
                if (Test-Path -LiteralPath $path) { Remove-Item -LiteralPath $path -Force -ErrorAction SilentlyContinue }
                $pd = New-PrnDocument $pdfPrinter
                Update-PrnPageCount $pd
                $pd.PrinterSettings.PrintToFile = $true
                $pd.PrinterSettings.PrintFileName = $path
                Show-OLoader $x.Win $true 'Pravim PDF...'
                try {
                    $pd.Print()
                    $sw = [System.Diagnostics.Stopwatch]::StartNew()       # Windows upisuje fajl u pozadini
                    while (-not (Test-Path -LiteralPath $path) -and $sw.Elapsed.TotalSeconds -lt 20) { Flush-UI $x.Win; Start-Sleep -Milliseconds 150 }
                } finally { Show-OLoader $x.Win $false }
                $folder = Split-Path -Parent $path
                if ([string]$state.IniSaved['Kompanija/PdfFolder'] -cne $folder) {
                    if (Update-IniFile $IniFile ([ordered]@{ 'Kompanija/PdfFolder' = $folder })) { $state.IniSaved['Kompanija/PdfFolder'] = $folder }
                }
                if (-not (Test-Path -LiteralPath $path)) { Set-Msg $x.PrnStatus "PDF još nije upisan: $path (provjeri za koji trenutak)." 'err'; return }
                Write-AuditLog "PDF     $($opts.Title) $num -> $path ($($state.Prn.Total) str.)"
                Set-Msg $x.PrnStatus "PDF je sačuvan: $path ($($state.Prn.Total) stranica)." 'ok'
                if ($x.PrnOpen.IsChecked -eq $true) { try { Start-Process -FilePath $path } catch { } }
            }
        }
    } catch {
        Set-Msg $x.PrnStatus ('Greška pri ispisu: ' + $_.Exception.Message) 'err'
    } finally {
        if ($state.Prn.Logo) { try { $state.Prn.Logo.Dispose() } catch { } }
    }
}
