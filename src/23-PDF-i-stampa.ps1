
# =====================================================================
#  PDF I STAMPA DOKUMENATA (narudzbenice i dokumenti): Cer IT 3.2
#  Crta se preko System.Drawing.Printing: Pregled (PrintPreviewDialog), Stampa (izbor stampaca),
#  PDF ("Microsoft Print to PDF", u fajl bez dijaloga). Zaglavlje: Podesavanja - Podaci o kompaniji.
#  4.3.0: nacrti izgleda (Moderan, Minimalisticki, Elegantan, Snazan, Svjez 2027) sa pregledom u prozoru - vidi NACRTI dolje.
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
    if ($state.Prn.Opts.Design -and $state.Prn.Opts.Design -ne 'KLASIK') { Invoke-PrnPageX $e; return }      # 4.3.0: nacrt (dolje); Klasican kao ranije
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

# =====================================================================
#  4.3.0: NACRTI IZGLEDA DOKUMENATA (2027) - isti podaci, drugaciji oblik ispisa. Klasican (dosadasnji) ispis gore ostaje
#  kakav je bio; nacrt se bira u prozoru PDF i stampa (pregled prve strane sa podacima dokumenta) i po izboru pamti za
#  vrstu dokumenta (config.ini [Ispis] Nacrti = vrsta:NACRT:RRGGBB;...). Opis nacrta: resursi\nacrti-ispisa.xml, a fajl
#  nacrti-ispisa.xml pored config.ini dodaje svoje ili mijenja ugradjene (isti id). Popis (inventar) ostaje klasican.
#  Crtanje ide kroz male funkcije Px* (System.Drawing; $p.Rec = snimak koraka umjesto crtanja - provjera bez Windowsa).
# =====================================================================
$PrnAccents = [ordered]@{ '#E8830C' = 'Narandžasta (CEROVO)'; '#2563EB' = 'Plava'; '#0F7B8A' = 'Tirkizna'; '#059669' = 'Zelena'; '#7C3AED' = 'Ljubičasta'
                          '#9F1239' = 'Bordo'; '#1E3A5F' = 'Tamnoplava'; '#334155' = 'Grafit'; '#111827' = 'Crna'
                          '#13294B' = 'Teget'; '#3D5A80' = 'Čelično plava'; '#0E4D5C' = 'Petrolej'; '#1F4D3A' = 'Šumska zelena'; '#4F5D2F' = 'Maslinasta'
                          '#6E2C1F' = 'Kestenjasta'; '#2B2F36' = 'Antracit' }    # 4.6.0: ozbiljnije boje
# 4.6.0: fontovi nacrta. Own = ugradjen u Cer IT (SIL Open Font License; samo PDF / stampa iz Cer IT-a, ne instalira se u Windows - u
# Pantheonov oblik ide Windows zamjena iz $PrnWinSub). H / HS = font i stil naslova uz taj font. Off = Officeov font (nije na svakom
# racunaru - nudi se samo ako je instaliran).
$PrnFonts = [ordered]@{
    'Figtree' = @{ H = 'Figtree SemiBold'; HS = ''; Own = $true; Opis = 'Figtree (ugrađen u Cer IT)' }
    'Inter' = @{ H = 'Inter'; HS = 'B'; Own = $true; Opis = 'Inter (ugrađen u Cer IT)' }
    'Segoe UI' = @{ H = 'Segoe UI Semibold'; HS = '' }; 'Calibri' = @{ H = 'Calibri'; HS = 'B' }; 'Cambria' = @{ H = 'Cambria'; HS = 'B' }
    'Georgia' = @{ H = 'Georgia'; HS = 'B' }; 'Palatino Linotype' = @{ H = 'Palatino Linotype'; HS = 'B' }; 'Constantia' = @{ H = 'Constantia'; HS = 'B' }
    'Corbel' = @{ H = 'Corbel'; HS = 'B' }; 'Bahnschrift' = @{ H = 'Bahnschrift'; HS = 'B' }; 'Franklin Gothic Medium' = @{ H = 'Franklin Gothic Medium'; HS = '' }
    'Sitka Text' = @{ H = 'Sitka Heading'; HS = 'B' }; 'Arial' = @{ H = 'Arial'; HS = 'B' }; 'Tahoma' = @{ H = 'Tahoma'; HS = 'B' }
    'Verdana' = @{ H = 'Verdana'; HS = 'B' }; 'Times New Roman' = @{ H = 'Times New Roman'; HS = 'B' }
    'Book Antiqua' = @{ H = 'Book Antiqua'; HS = 'B'; Off = $true }; 'Garamond' = @{ H = 'Garamond'; HS = 'B'; Off = $true }
    'Century Gothic' = @{ H = 'Century Gothic'; HS = 'B'; Off = $true }
}
$PrnWinSub = @{ 'Figtree' = 'Segoe UI'; 'Figtree SemiBold' = 'Segoe UI Semibold'; 'Figtree Light' = 'Segoe UI Light'; 'Inter' = 'Segoe UI' }
# ugradjeni fontovi: jednom raspakovani u %LOCALAPPDATA%\CerIT\Fontovi\Figtree-2.001 (Inter iz fonta aplikacije), PrivateFontCollection
function Initialize-PrnFonts {
    if ($state.PrnFontTried) { return }
    $state.PrnFontTried = $true
    $state.PrnFontFams = @{}
    try {
        $base = $env:LOCALAPPDATA; if (-not $base) { $base = [IO.Path]::GetTempPath() }
        $dir = Join-Path $base 'CerIT\Fontovi\Figtree-2.001'
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $files = [ordered]@{
            'Figtree-Regular.ttf'    = { Get-CerBase64 'resursi\Figtree-Regular.ttf' }
            'Figtree-Italic.ttf'     = { Get-CerBase64 'resursi\Figtree-Italic.ttf' }
            'Figtree-Bold.ttf'       = { Get-CerBase64 'resursi\Figtree-Bold.ttf' }
            'Figtree-BoldItalic.ttf' = { Get-CerBase64 'resursi\Figtree-BoldItalic.ttf' }
            'Figtree-SemiBold.ttf'   = { Get-CerBase64 'resursi\Figtree-SemiBold.ttf' }
            'Figtree-Light.ttf'      = { Get-CerBase64 'resursi\Figtree-Light.ttf' }
        }
        $paths = New-Object System.Collections.ArrayList
        foreach ($n in $files.Keys) {
            $p = Join-Path $dir $n
            try {
                $bytes = [Convert]::FromBase64String([string](& $files[$n]))
                $cur = $(if (Test-Path -LiteralPath $p) { (Get-Item -LiteralPath $p).Length } else { -1 })
                if ($cur -ne $bytes.Length) { $tmp = $p + '.tmp'; [IO.File]::WriteAllBytes($tmp, $bytes); Move-Item -LiteralPath $tmp -Destination $p -Force }
            } catch { }                                                         # fajl zakljucan (drugi prozor ga vec koristi)
            if (Test-Path -LiteralPath $p) { [void]$paths.Add($p) }
        }
        $lic = Join-Path $dir 'OFL.txt'
        if (-not (Test-Path -LiteralPath $lic)) { try { [IO.File]::WriteAllText($lic, (Get-CerText 'resursi\Figtree-OFL.txt'), [Text.Encoding]::UTF8) } catch { } }
        $idir = Initialize-AppFont
        if ($idir) { foreach ($n in @('Inter-Regular.ttf', 'Inter-Bold.ttf')) { $p = Join-Path $idir $n; if (Test-Path -LiteralPath $p) { [void]$paths.Add($p) } } }
        $coll = New-Object System.Drawing.Text.PrivateFontCollection
        foreach ($p in $paths) { try { $coll.AddFontFile($p) } catch { } }
        foreach ($ff in $coll.Families) { $state.PrnFontFams[$ff.Name] = $ff }
        $state.PrnFontColl = $coll
    } catch { }
}
function Get-PrnOwnFamily([string]$fam) {
    if ($fam -notlike 'Figtree*' -and $fam -ne 'Inter') { return $null }
    Initialize-PrnFonts
    if ($state.PrnFontFams.ContainsKey($fam)) { return $state.PrnFontFams[$fam] }
    return $null
}
# font za Pantheonov oblik: ugradjeni Cer IT font -> Windows zamjena (Pantheon ga ne bi nasao na racunaru koji stampa)
function Get-PrnWinFont([string]$fam) { if ($PrnWinSub.ContainsKey($fam)) { return $PrnWinSub[$fam] }; return $fam }
# fontovi za izbor: ugradjeni (osim za Pantheon) + Windows fontovi; Officeovi samo ako su instalirani
function Get-PrnFontList([bool]$pantheon) {
    $inst = $null
    try { $ic = New-Object System.Drawing.Text.InstalledFontCollection; $inst = @{}; foreach ($ff in $ic.Families) { $inst[$ff.Name] = $true }; $ic.Dispose() } catch { $inst = $null }
    $out = New-Object System.Collections.ArrayList
    foreach ($k in $PrnFonts.Keys) {
        $v = $PrnFonts[$k]
        if ($v.Own) { if (-not $pantheon) { [void]$out.Add($k) }; continue }
        if ($null -ne $inst -and -not $inst.ContainsKey($k)) { continue }
        if ($null -eq $inst -and $v.Off) { continue }
        [void]$out.Add($k)
    }
    return , $out
}
$PrnZag = @('KARTICA', 'MINIMAL', 'CENTAR', 'TRAKA', 'STRIPE')
$PrnTab = @('ZEBRA', 'LINIJE', 'TAMNA', 'PILL', 'DUPLA')
$PrnZbir = @('KARTICA', 'LINIJE', 'TRAKA')
$PrnHexRx = '^#[0-9A-Fa-f]{6}$'

# Nacrti: Klasican + ugradjeni iz XML-a + svoji pored config.ini (kes; -Reload procita ponovo)
# 4.7.0: stil po ulozi polja (nacrt sacuvan iz koda oblika): <uloga ime="HEAD" font=".." podebljano="1" boja="#.." pozadina="#.." okvir="8" bojaOkvira="#.." debljinaOkvira="1"/>
# Atribut kojeg nema = ne mijenja se; pozadina="" = bez pozadine. Vraca @{ ULOGA = @{ Font; B; Color; Fill; Typ; FC; FW } } ili $null
function Get-PrnDesignRoles($n) {
    $out = @{}
    foreach ($u in @($n.SelectNodes('uloga'))) {
        $rn = ([string]$u.GetAttribute('ime')).Trim().ToUpperInvariant()
        if ($rn -notmatch '^(TITLE|NAME|HEAD|DATA|TOTAL|GRAND|BOX|OTHER|LINE)$') { continue }
        $hx = { param($k) $v = ([string]$u.GetAttribute($k)).Trim(); if ($v -match $PrnHexRx) { return $v.ToUpperInvariant() }; return '' }
        $r = @{ Font = ''; B = ''; Color = (& $hx 'boja'); Fill = $null; Typ = $null; FC = (& $hx 'bojaOkvira'); FW = 0.0 }
        $fn = ([string]$u.GetAttribute('font')).Trim(); if ($fn.Length -le 60 -and $fn -notmatch '[<>"]') { $r.Font = $fn }
        $b = ([string]$u.GetAttribute('podebljano')).Trim(); if ($b -eq '0' -or $b -eq '1') { $r.B = $b }
        if ($u.HasAttribute('pozadina')) { $r.Fill = (& $hx 'pozadina') }
        $t = 0; if ([int]::TryParse(([string]$u.GetAttribute('okvir')).Trim(), [ref]$t) -and $t -ge 0 -and $t -le 15) { $r.Typ = $t }
        $w = 0.0
        foreach ($k in @('debljinaOkvira', 'debljina')) { if ([double]::TryParse(([string]$u.GetAttribute($k)).Trim(), [Globalization.NumberStyles]::Float, $PrnEn, [ref]$w) -and $w -gt 0 -and $w -le 10) { $r.FW = $w; break } }
        $out[$rn] = $r
    }
    if ($out.Count -eq 0) { return $null }
    return $out
}
function Get-PrnDesigns([switch]$Reload) {
    if ($null -ne $state.PrnDesigns -and -not $Reload) { return $state.PrnDesigns }
    $list = [ordered]@{}
    $list['KLASIK'] = @{ Id = 'KLASIK'; Naziv = 'Klasičan'; Opis = 'Dosadašnji izgled, bez ikakvih promjena.'; Akcent = ''; Own = $false }
    $srcs = New-Object System.Collections.ArrayList
    try { [void]$srcs.Add(@{ Own = $false; Text = (Get-CerText 'resursi\nacrti-ispisa.xml') }) } catch { }
    try {
        $own = Join-Path (Split-Path -Parent $IniFile) 'nacrti-ispisa.xml'
        if (Test-Path -LiteralPath $own) { [void]$srcs.Add(@{ Own = $true; Text = [IO.File]::ReadAllText($own, [Text.Encoding]::UTF8) }) }
    } catch { }
    foreach ($src in $srcs) {
        $x = $null
        try { $x = [xml]$src.Text } catch { continue }
        foreach ($n in @($x.SelectNodes('/nacrti/nacrt'))) {
            $id = ([string]$n.GetAttribute('id')).Trim().ToUpperInvariant()
            if ($id -notmatch '^[A-Z0-9_]{2,20}$' -or $id -eq 'KLASIK') { continue }
            $at = { param($k, $def) $v = ([string]$n.GetAttribute($k)).Trim(); if ($v) { return $v } return $def }
            $num = { param($k, [double]$def, [double]$lo, [double]$hi) $v = 0.0
                if ([double]::TryParse((& $at $k ''), [Globalization.NumberStyles]::Float, $PrnEn, [ref]$v) -and $v -ge $lo -and $v -le $hi) { return $v } return $def }
            $pick = { param($k, $all) $v = (& $at $k '').ToUpperInvariant(); if ($all -contains $v) { return $v } return $all[0] }
            $font = & $at 'font' 'Segoe UI'
            $ak = & $at 'akcent' '#2563EB'; if ($ak -notmatch $PrnHexRx) { $ak = '#2563EB' }
            $ak2 = & $at 'akcent2' ''; if ($ak2 -notmatch $PrnHexRx) { $ak2 = '' }
            $list[$id] = @{
                Id = $id; Naziv = (& $at 'naziv' $id); Opis = (& $at 'opis' ''); Own = [bool]$src.Own
                Font = $font; FontH = (& $at 'fontNaslov' $font); StilH = (& $at 'naslovStil' '').ToUpperInvariant(); Size = (& $num 'velicina' 7.6 6.5 9)
                Akcent = $ak.ToUpperInvariant(); Akcent2 = $ak2.ToUpperInvariant()
                Zag = (& $pick 'zaglavlje' $PrnZag); Tab = (& $pick 'tabela' $PrnTab); Zbir = (& $pick 'zbir' $PrnZbir); R = (& $num 'uglovi' 6 0 16)
                Uloge = (Get-PrnDesignRoles $n); Izvor = (& $at 'izvor' '')
            }
        }
    }
    $state.PrnDesigns = $list
    return $list
}
# Zapamceni nacrti po vrsti dokumenta (config.ini [Ispis] Nacrti = vrsta:NACRT:boja[:font];...): @{ '3000' = @{ Id; Akcent; Font } }
function Get-PrnDesignMap {
    $m = @{}
    foreach ($part in ([string]$state.IniSaved['Ispis/Nacrti']).Split(';')) {
        $a = $part.Trim().Split(':')
        if ($a.Count -lt 2 -or -not $a[0].Trim()) { continue }
        $hx = $(if ($a.Count -ge 3 -and ('#' + $a[2].Trim()) -match $PrnHexRx) { '#' + $a[2].Trim().ToUpperInvariant() } else { '' })
        $fo = $(if ($a.Count -ge 4 -and $PrnFonts.Contains($a[3].Trim())) { $a[3].Trim() } else { '' })
        $m[$a[0].Trim()] = @{ Id = $a[1].Trim().ToUpperInvariant(); Akcent = $hx; Font = $fo }
    }
    return $m
}
function Set-PrnDesignFor([string]$vrsta, [string]$id, [string]$accent, [string]$font = '') {
    $vrsta = $vrsta.Trim()
    if (-not $vrsta) { return $false }
    $m = Get-PrnDesignMap
    if (-not $id -or $id -eq 'KLASIK') { $m.Remove($vrsta) } else { $m[$vrsta] = @{ Id = $id; Akcent = $accent; Font = $font } }
    $txt = (@($m.Keys | Sort-Object | ForEach-Object { "$($_):$($m[$_].Id)$(if ($m[$_].Akcent -or $m[$_].Font) { ':' + ([string]$m[$_].Akcent).TrimStart('#') })$(if ($m[$_].Font) { ':' + $m[$_].Font })" }) -join ';')
    if (Update-IniFile $IniFile ([ordered]@{ 'Ispis/Nacrti' = $txt })) { $state.IniSaved['Ispis/Nacrti'] = $txt; return $true }
    return $false
}

# ---------- crtanje: male funkcije (System.Drawing ili snimak) ----------
function Get-PxColor([string]$c) {
    $h = $c.TrimStart('#')
    $a = 255
    if ($h.Length -eq 8) { $a = [Convert]::ToInt32($h.Substring(0, 2), 16); $h = $h.Substring(2) }
    return [System.Drawing.Color]::FromArgb($a, [Convert]::ToInt32($h.Substring(0, 2), 16), [Convert]::ToInt32($h.Substring(2, 2), 16), [Convert]::ToInt32($h.Substring(4, 2), 16))
}
function Get-PxBrush($p, [string]$c) {
    if (-not $p.Brushes.ContainsKey($c)) { $p.Brushes[$c] = New-Object System.Drawing.SolidBrush((Get-PxColor $c)) }
    return $p.Brushes[$c]
}
function Get-PxPen($p, [string]$c, [double]$w) {
    $k = "$c|$w"
    if (-not $p.Pens.ContainsKey($k)) { $p.Pens[$k] = New-Object System.Drawing.Pen((Get-PxColor $c), [single]$w) }
    return $p.Pens[$k]
}
function Get-PxFont($p, [string]$fam, [double]$size, [string]$style = '') {
    $k = "$fam|$size|$style"
    if ($p.Fonts.ContainsKey($k)) { return $p.Fonts[$k] }
    if ($p.Rec) { $f = @{ Fam = $fam; Size = $size; Style = $style } }
    else {
        $st = [System.Drawing.FontStyle]::Regular
        if ($style.Contains('B')) { $st = $st -bor [System.Drawing.FontStyle]::Bold }
        if ($style.Contains('I')) { $st = $st -bor [System.Drawing.FontStyle]::Italic }
        $f = $null
        $own = Get-PrnOwnFamily $fam                                    # 4.6.0: ugradjeni font (Figtree, Inter)
        if ($null -ne $own) {
            $s2 = $st
            if (-not $own.IsStyleAvailable($s2)) { $s2 = $s2 -band (-bnot [System.Drawing.FontStyle]::Italic) }
            if (-not $own.IsStyleAvailable($s2)) { $s2 = [System.Drawing.FontStyle]::Regular }
            try { $f = New-Object System.Drawing.Font($own, [single]$size, $s2) } catch { $f = $null }
        } else {
            try { $f = New-Object System.Drawing.Font($fam, [single]$size, $st) } catch { $f = $null }
            if ($null -ne $f -and $f.Name -ne $fam) { $f.Dispose(); $f = $null }
        }
        if ($null -eq $f) { $f = New-Object System.Drawing.Font('Segoe UI', [single]$size, $st) }   # font nije instaliran - Segoe UI iste velicine
    }
    $p.Fonts[$k] = $f
    return $f
}
function Get-PxH($p, $f) {
    if ($p.Rec) { return $f.Size * $(if ($f.Fam -like 'Georgia*') { 1.58 } elseif ($f.Fam -like 'Bahnschrift*') { 1.67 } else { 1.85 }) }
    return [double]$f.GetHeight($p.G)
}
function Get-PxW($p, [string]$s, $f, [double]$track = 0) {
    if (-not $s) { return 0.0 }
    if ($p.Rec) {
        $k = $(if ($f.Style.Contains('B')) { 0.6 } else { 0.55 })
        if ($f.Fam -like 'Georgia*') { $k += 0.04 } elseif ($f.Fam -like 'Bahnschrift*') { $k -= 0.05 } elseif ($f.Fam -like '*Light') { $k -= 0.02 }
        return $s.Length * $f.Size * 1.389 * $k + $track * ($s.Length - 1)
    }
    if ($track -gt 0) { $t = 0.0; foreach ($ch in $s.ToCharArray()) { $t += [double]$p.G.MeasureString([string]$ch, $f, 100000, $p.Fmt0).Width }; return $t + $track * ($s.Length - 1) }
    return [double]$p.G.MeasureString($s, $f, 100000, $p.Fmt0).Width
}
# tekst u polju sirine $w (L / R / C), u jednom redu (predugacak: ...); $track = razmak izmedju slova (razmaknuta VELIKA slova)
function Write-PxText($p, [string]$s, $f, [double]$x, [double]$y, [double]$w, [string]$a = 'L', [string]$c = '#1F2328', [double]$track = 0) {
    if (-not $s) { return }
    if ($p.Rec) { [void]$p.G.Add(@{ Op = 'T'; S = $s; Fam = $f.Fam; Size = $f.Size; Style = $f.Style; X = $x; Y = $y; W = $w; A = $a; C = $c; Tr = $track }); return }
    $br = Get-PxBrush $p $c
    if ($track -gt 0) {
        $tot = Get-PxW $p $s $f $track
        $xx = $(switch ($a) { 'R' { $x + $w - $tot } 'C' { $x + ($w - $tot) / 2 } default { $x } })
        foreach ($ch in $s.ToCharArray()) {
            $p.G.DrawString([string]$ch, $f, $br, [single]$xx, [single]$y, $p.Fmt0)
            $xx += [double]$p.G.MeasureString([string]$ch, $f, 100000, $p.Fmt0).Width + $track
        }
        return
    }
    $fmt = $(switch ($a) { 'R' { $p.FmtR } 'C' { $p.FmtC } default { $p.FmtL } })
    $p.G.DrawString($s, $f, $br, (New-Object System.Drawing.RectangleF([single]$x, [single]$y, [single]$w, [single]((Get-PxH $p $f) + 2))), $fmt)
}
function New-PxRound([double]$x, [double]$y, [double]$w, [double]$h, [double]$r) {
    $gp = New-Object System.Drawing.Drawing2D.GraphicsPath
    $d = [Math]::Min(2 * $r, [Math]::Min($w, $h))
    if ($d -lt 0.5) { $gp.AddRectangle((New-Object System.Drawing.RectangleF([single]$x, [single]$y, [single][Math]::Max(0.1, $w), [single][Math]::Max(0.1, $h)))); return $gp }   # 4.7.0
    $gp.AddArc([single]$x, [single]$y, [single]$d, [single]$d, 180, 90)
    $gp.AddArc([single]($x + $w - $d), [single]$y, [single]$d, [single]$d, 270, 90)
    $gp.AddArc([single]($x + $w - $d), [single]($y + $h - $d), [single]$d, [single]$d, 0, 90)
    $gp.AddArc([single]$x, [single]($y + $h - $d), [single]$d, [single]$d, 90, 90)
    $gp.CloseFigure()
    return $gp
}
function Add-PxFill($p, [double]$x, [double]$y, [double]$w, [double]$h, [string]$c, [double]$r = 0) {
    if ($w -le 0 -or $h -le 0) { return }
    if ($p.Rec) { [void]$p.G.Add(@{ Op = 'F'; X = $x; Y = $y; W = $w; H = $h; C = $c; R = $r }); return }
    if ($r -gt 0.5) { $gp = New-PxRound $x $y $w $h $r; $p.G.FillPath((Get-PxBrush $p $c), $gp); $gp.Dispose() }
    else { $p.G.FillRectangle((Get-PxBrush $p $c), [single]$x, [single]$y, [single]$w, [single]$h) }
}
function Add-PxBox($p, [double]$x, [double]$y, [double]$w, [double]$h, [string]$c, [double]$lw = 0.8, [double]$r = 0) {
    if ($w -lt 0) { $x += $w; $w = -$w }; if ($h -lt 0) { $y += $h; $h = -$h }            # 4.7.0: obrnute mjere iz oblika
    if ($p.Rec) { [void]$p.G.Add(@{ Op = 'B'; X = $x; Y = $y; W = $w; H = $h; C = $c; LW = $lw; R = $r }); return }
    if ($r -gt 0.5) { $gp = New-PxRound $x $y $w $h $r; $p.G.DrawPath((Get-PxPen $p $c $lw), $gp); $gp.Dispose() }
    else { $p.G.DrawRectangle((Get-PxPen $p $c $lw), [single]$x, [single]$y, [single]$w, [single]$h) }
}
function Add-PxLine($p, [double]$x1, [double]$y1, [double]$x2, [double]$y2, [string]$c, [double]$lw = 0.6) {
    if ($p.Rec) { [void]$p.G.Add(@{ Op = 'L'; X = $x1; Y = $y1; X2 = $x2; Y2 = $y2; C = $c; LW = $lw }); return }
    $p.G.DrawLine((Get-PxPen $p $c $lw), [single]$x1, [single]$y1, [single]$x2, [single]$y2)
}
# logo u okvir $mw x $mh (L / R / C); vraca @(sirina, visina) nacrtanog
function Add-PxLogo($p, [double]$x, [double]$y, [double]$mw, [double]$mh, [string]$a = 'L') {
    if (-not $p.Opts.Logo -or $null -eq $p.Logo) { return @(0.0, 0.0) }
    $iw0 = $(if ($p.Rec) { [double]$p.Logo.W } else { [double]$p.Logo.Width }); $ih0 = $(if ($p.Rec) { [double]$p.Logo.H } else { [double]$p.Logo.Height })
    $sc = [Math]::Min($mw / $iw0, $mh / $ih0)
    $iw = $iw0 * $sc; $ih = $ih0 * $sc
    $xx = $(switch ($a) { 'R' { $x + $mw - $iw } 'C' { $x + ($mw - $iw) / 2 } default { $x } })
    if ($p.Rec) { [void]$p.G.Add(@{ Op = 'I'; X = $xx; Y = $y; W = $iw; H = $ih }) }
    else { $p.G.DrawImage($p.Logo, [single]$xx, [single]$y, [single]$iw, [single]$ih) }
    return @($iw, $ih)
}
function Split-PxLines($p, [string]$text, $f, [double]$width) {
    $out = New-Object System.Collections.ArrayList
    foreach ($para in ($text -split "`n")) {
        $para = $para.TrimEnd()
        if (-not $para) { [void]$out.Add(''); continue }
        $line = ''
        foreach ($word in ($para -split ' ')) {
            $try = $(if ($line) { "$line $word" } else { $word })
            if ((Get-PxW $p $try $f) -le $width) { $line = $try; continue }
            if ($line) { [void]$out.Add($line) }
            $line = $word
            while ((Get-PxW $p $line $f) -gt $width -and $line.Length -gt 1) {
                $k = $line.Length - 1
                while ($k -gt 1 -and (Get-PxW $p $line.Substring(0, $k) $f) -gt $width) { $k-- }
                [void]$out.Add($line.Substring(0, $k)); $line = $line.Substring($k)
            }
        }
        if ($line) { [void]$out.Add($line) }
    }
    return , $out
}
function Clear-PxCache {
    $p = $state.Prn
    if ($null -eq $p) { return }
    if (-not $p.Rec) {
        foreach ($k in @('Fonts', 'Brushes', 'Pens')) { if ($p[$k]) { foreach ($o in $p[$k].Values) { try { $o.Dispose() } catch { } } } }
        foreach ($k in @('FmtL', 'FmtR', 'FmtC', 'Fmt0')) { if ($p[$k]) { try { $p[$k].Dispose() } catch { } } }
    }
    $p.Fonts = @{}; $p.Brushes = @{}; $p.Pens = @{}; $p.X = $null; $p.FmtL = $null
}

# ---------- nacrt: boje, fontovi i tekstovi za jedan prolaz ----------
function Initialize-PxDesign($p) {
    if ($null -ne $p.X) { return }
    if ($null -eq $p.Fonts) { $p.Fonts = @{}; $p.Brushes = @{}; $p.Pens = @{} }
    if (-not $p.Rec -and $null -eq $p.FmtL) {
        $mk = { param($al) $f = New-Object System.Drawing.StringFormat([System.Drawing.StringFormat]::GenericTypographic); $f.Alignment = $al
            $f.Trimming = 'EllipsisCharacter'; $f.FormatFlags = $f.FormatFlags -bor [System.Drawing.StringFormatFlags]::NoWrap; return $f }
        $p.FmtL = & $mk 'Near'; $p.FmtR = & $mk 'Far'; $p.FmtC = & $mk 'Center'
        $p.Fmt0 = New-Object System.Drawing.StringFormat([System.Drawing.StringFormat]::GenericTypographic)
        $p.Fmt0.FormatFlags = $p.Fmt0.FormatFlags -bor [System.Drawing.StringFormatFlags]::MeasureTrailingSpaces
    }
    $all = Get-PrnDesigns
    $d = $all[[string]$p.Opts.Design]
    if ($null -eq $d -or $d.Id -eq 'KLASIK') { $d = $all[@($all.Keys)[1]] }
    $acc = $(if ([string]$p.Opts.Accent -match $PrnHexRx) { ([string]$p.Opts.Accent).ToUpperInvariant() } else { $d.Akcent })
    $s = [double]$d.Size
    $fb = $d.Font; $fh = $d.FontH; $sh = [string]$d.StilH
    $fo = [string]$p.Opts.Font
    if ($fo -and $PrnFonts.Contains($fo)) { $fb = $fo; $fh = [string]$PrnFonts[$fo].H; $sh = [string]$PrnFonts[$fo].HS }   # 4.6.0: font po izboru
    $Z = @{
        FH = $fh
        D = $d; Zag = $d.Zag; Tab = $d.Tab; Zbir = $d.Zbir; R = [double]$d.R
        Acc = $acc; Acc2 = $(if ($d.Akcent2) { $d.Akcent2 } else { $acc })
        AccDeep = (Get-TblMix $acc '#000000' 0.32); AccSoft = (Get-TblMix $acc '#FFFFFF' 0.88); AccSoft2 = (Get-TblMix $acc '#FFFFFF' 0.95)
        AccLight = (Get-TblMix $acc '#FFFFFF' 0.55)
        Dark = (Get-TblMix '#111827' $acc 0.14); Ink = '#1F2328'; Muted = '#6B7280'; Line = '#E3E6EA'; Soft = '#F4F5F7'; Zebra = '#F7F8FA'
        FN = (Get-PxFont $p $fb $s); FB = (Get-PxFont $p $fb $s 'B'); FS = (Get-PxFont $p $fb ($s - 1)); FSB = (Get-PxFont $p $fb ($s - 1) 'B')
        FD = (Get-PxFont $p $fb ($s - 0.6)); FLab = (Get-PxFont $p $fb ($s - 1.7) 'B'); FCust = (Get-PxFont $p $fb ($s + 1.2) 'B')
        FName = (Get-PxFont $p $fh ($s + 3) $(if ($sh) { $sh } elseif ($fh -eq $fb) { 'B' } else { '' }))
        FTitle = (Get-PxFont $p $fh $(if ($d.Zag -eq 'MINIMAL') { $s + 16 } elseif ($d.Zag -eq 'STRIPE') { $s + 18 } else { $s + 14 }) $sh)
        FNum = (Get-PxFont $p $fb ($s + 2.6) 'B'); FTot = (Get-PxFont $p $(if ($d.Zag -eq 'CENTAR' -or $d.Zag -eq 'STRIPE') { $fh } else { $fb }) ($s + 5) 'B')
        FTotL = (Get-PxFont $p $fb ($s + 0.6) 'B'); FHead = (Get-PxFont $p $fb ($s - 1) 'B')
    }
    # tekstovi: firma, kupac, podaci o dokumentu
    $h = $p.D.H
    $ca = @(([string]$p.Comp.A -split "`n") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $cb = @(([string]$p.Comp.B -split "`n") | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $Z.CompName = $(if ($ca.Count) { $ca[0] } else { '' })
    $Z.CompDetA = @($ca | Select-Object -Skip 1); $Z.CompDetB = $cb
    $Z.CompDet = @($Z.CompDetA + $cb)
    $Z.Num = ([string]$h['Broj']).Trim()
    $Z.VrstaNaziv = ([string]$h['VrstaNaziv']).Trim()
    $pcode = (@(([string]$h['DrzavaISO']).Trim(), ([string]$h['Posta']).Trim()) | Where-Object { $_ }) -join '-'
    $Z.CustName = ([string]$h['KupacNaziv']).Trim()
    $Z.CustLines = @(@(([string]$h['Adresa']).Trim(), ((@($pcode, ([string]$h['Mjesto']).Trim()) | Where-Object { $_ }) -join '  ')) | Where-Object { $_ })
    $ids = @()
    if (([string]$h['PIB']).Trim()) { $ids += 'PIB ' + ([string]$h['PIB']).Trim() }
    if (([string]$h['PDV']).Trim()) { $ids += 'PDV ' + ([string]$h['PDV']).Trim() }
    if (([string]$h['Tel']).Trim()) { $ids += 'Tel. ' + ([string]$h['Tel']).Trim() }
    $Z.CustIds = $ids
    $meta = New-Object System.Collections.ArrayList
    if ($h['Datum'] -is [datetime]) { [void]$meta.Add(@('Datum', $h['Datum'].ToString('dd.MM.yyyy'))) }
    if ($h['Vazenje'] -is [datetime]) { [void]$meta.Add(@('Važi do', $h['Vazenje'].ToString('dd.MM.yyyy'))) }
    if ($h['RokPlacanja'] -is [datetime]) { [void]$meta.Add(@('Rok plaćanja', $h['RokPlacanja'].ToString('dd.MM.yyyy'))) }
    [void]$meta.Add(@('Valuta', $p.D.Cur))
    $Z.Meta = $meta
    $Z.Clerk = ([string]$h['Odgovorni']).Trim()
    $p.X = $Z
}
# kupac: naziv, adresa, mjesto, PIB / PDV / telefon; vraca visinu (-Measure: bez crtanja)
function Write-PxCust($p, [double]$x, [double]$y, [double]$w, [string]$a = 'L', [switch]$Measure) {
    $Z = $p.X; $y0 = $y
    if ($Z.CustName) {                                                       # dug naziv: najvise dva reda
        $nl = Split-PxLines $p $Z.CustName $Z.FCust $w
        for ($i = 0; $i -lt [Math]::Min(2, $nl.Count); $i++) { if (-not $Measure) { Write-PxText $p $nl[$i] $Z.FCust $x $y $w $a $Z.Ink }; $y += (Get-PxH $p $Z.FCust) + 1 }
    }
    foreach ($ln in $Z.CustLines) { if (-not $Measure) { Write-PxText $p $ln $Z.FN $x $y $w $a $Z.Ink }; $y += Get-PxH $p $Z.FN }
    if ($Z.CustIds.Count) {
        $y += 3
        foreach ($ln in (Split-PxLines $p ($Z.CustIds -join '   ') $Z.FS $w)) { if (-not $Measure) { Write-PxText $p $ln $Z.FS $x $y $w $a $Z.Muted }; $y += Get-PxH $p $Z.FS }
    }
    return $y - $y0
}
# oznaka (mala razmaknuta VELIKA slova) i vrijednost ispod; vraca y ispod
function Write-PxLV($p, [string]$lab, [string]$val, [double]$x, [double]$y, [double]$w, [string]$a = 'L', [string]$lc = '', [string]$vc = '') {
    $Z = $p.X
    Write-PxText $p $lab.ToUpper() $Z.FLab $x $y $w $a $(if ($lc) { $lc } else { $Z.Muted }) 0.9
    $y += (Get-PxH $p $Z.FLab) + 1
    Write-PxText $p $val $Z.FB $x $y $w $a $(if ($vc) { $vc } else { $Z.Ink })
    return $y + (Get-PxH $p $Z.FB)
}
function Write-PxCompany($p, [double]$x, [double]$y, [double]$w, [string]$a, [string]$nc, [string]$dc, [int]$max = 6) {
    $Z = $p.X; $y0 = $y
    if ($Z.CompName) { Write-PxText $p $Z.CompName $Z.FName $x $y $w $a $nc; $y += (Get-PxH $p $Z.FName) + 1 }
    $i = 0
    foreach ($ln in $Z.CompDet) { if ($i -ge $max) { break }; Write-PxText $p $ln $Z.FS $x $y $w $a $dc; $y += Get-PxH $p $Z.FS; $i++ }
    return $y - $y0
}

# ---------- zaglavlja prve strane (vracaju y ispod) ----------
function Write-PxTopKartica($p, [double]$PW) {
    $Z = $p.X; $L = $p.L; $R = $p.R; $W = $R - $L
    $y0 = 46
    $lg = Add-PxLogo $p $L $y0 170 62 'L'
    $ch = Write-PxCompany $p ($L + $W * 0.38) $y0 ($W * 0.62) 'R' $Z.Ink $Z.Muted 5
    $y = [Math]::Max($y0 + $lg[1], $y0 + $ch) + 14
    Add-PxLine $p $L $y $R $y $Z.Line 0.8
    Add-PxFill $p $L ($y - 1.3) 90 2.8 $Z.Acc 1.4
    $y += 22
    $ty = $y
    Write-PxText $p $p.Opts.Title $Z.FTitle $L $ty ($W * 0.52) 'L' $Z.Ink
    $ty += (Get-PxH $p $Z.FTitle) - 3
    Write-PxText $p $Z.Num $Z.FNum $L $ty ($W * 0.52) 'L' $Z.Acc
    $ty += (Get-PxH $p $Z.FNum) + 2
    if ($Z.VrstaNaziv) { Write-PxText $p $Z.VrstaNaziv $Z.FS $L $ty ($W * 0.52) 'L' $Z.Muted; $ty += Get-PxH $p $Z.FS }
    $cx = $L + $W * 0.55; $cw = $W * 0.45
    $chh = Write-PxCust $p ($cx + 16) 0 ($cw - 32) -Measure
    $hh = $chh + (Get-PxH $p $Z.FLab) + 30
    Add-PxFill $p $cx $y $cw $hh $Z.Soft $Z.R
    Write-PxText $p 'KUPAC' $Z.FLab ($cx + 16) ($y + 12) ($cw - 32) 'L' $Z.Acc 1.1
    [void](Write-PxCust $p ($cx + 16) ($y + 14 + (Get-PxH $p $Z.FLab) + 3) ($cw - 32))
    $y = [Math]::Max($ty, $y + $hh) + 16
    $items = New-Object System.Collections.ArrayList
    foreach ($m in $Z.Meta) { [void]$items.Add($m) }
    if ($Z.Clerk) { [void]$items.Add(@('Odgovorno lice', $Z.Clerk)) }
    $sh = (Get-PxH $p $Z.FLab) + (Get-PxH $p $Z.FB) + 20
    Add-PxBox $p $L $y $W $sh $Z.Line 0.8 $Z.R
    $iw = $W / $items.Count
    for ($i = 0; $i -lt $items.Count; $i++) {
        $ix = $L + $i * $iw
        if ($i -gt 0) { Add-PxLine $p $ix ($y + 9) $ix ($y + $sh - 9) $Z.Line 0.8 }
        [void](Write-PxLV $p $items[$i][0] $items[$i][1] ($ix + 14) ($y + 9) ($iw - 24))
    }
    return $y + $sh + 18
}
function Write-PxTopMinimal($p, [double]$PW) {
    $Z = $p.X; $L = $p.L; $R = $p.R; $W = $R - $L
    $y0 = 50
    $lg = Add-PxLogo $p ($R - 140) $y0 140 52 'R'
    $ch = Write-PxCompany $p $L $y0 ($W * 0.6) 'L' $Z.Ink $Z.Muted 5
    $y = [Math]::Max($y0 + $lg[1], $y0 + $ch) + 44
    Write-PxText $p $p.Opts.Title.ToUpper() $Z.FTitle $L $y ($W * 0.62) 'L' $Z.Ink 5
    $th = Get-PxH $p $Z.FTitle
    Write-PxText $p $Z.Num $Z.FNum ($L + $W * 0.5) ($y + $th - (Get-PxH $p $Z.FNum) - 4) ($W * 0.5) 'R' $Z.Muted
    $y += $th + 8
    Add-PxLine $p $L $y $R $y $Z.Ink 1.1
    $y += 18
    $c1 = $L; $c2 = $L + $W * 0.5; $c3 = $L + $W * 0.75
    Write-PxText $p 'KUPAC' $Z.FLab $c1 $y ($W * 0.45) 'L' $Z.Muted 0.9
    $y1 = $y + (Get-PxH $p $Z.FLab) + 3
    $y1 += Write-PxCust $p $c1 $y1 ($W * 0.45)
    $y2 = $y
    foreach ($m in @($Z.Meta | Select-Object -First 2)) { $y2 = (Write-PxLV $p $m[0] $m[1] $c2 $y2 ($W * 0.23)) + 8 }
    $y3 = $y
    foreach ($m in @($Z.Meta | Select-Object -Skip 2)) { $y3 = (Write-PxLV $p $m[0] $m[1] $c3 $y3 ($W * 0.25)) + 8 }
    if ($Z.Clerk) { $y3 = (Write-PxLV $p 'Odgovorno lice' $Z.Clerk $c3 $y3 ($W * 0.25)) + 8 }
    return [Math]::Max([Math]::Max($y1, $y2), $y3) + 22
}
function Write-PxTopCentar($p, [double]$PW) {
    $Z = $p.X; $L = $p.L; $R = $p.R; $W = $R - $L
    $y = 40
    $lg = Add-PxLogo $p $L $y $W 54 'C'
    if ($lg[1] -gt 0) { $y += $lg[1] + 8 }
    if ($Z.CompName) { Write-PxText $p $Z.CompName $Z.FName $L $y $W 'C' $Z.Acc; $y += (Get-PxH $p $Z.FName) + 1 }
    if ($Z.CompDet.Count) {                                                  # redovi teksta A pa B, svaki spojen tackom (najvise 4 reda)
        $i = 0
        foreach ($grp in @($Z.CompDetA, $Z.CompDetB)) {
            if (@($grp).Count -eq 0) { continue }
            foreach ($ln in (Split-PxLines $p (@($grp) -join '  ·  ') $Z.FS ($W * 0.9))) { if ($i -ge 4) { break }; Write-PxText $p $ln $Z.FS $L $y $W 'C' $Z.Muted; $y += Get-PxH $p $Z.FS; $i++ }
        }
    }
    $y += 10
    Add-PxLine $p $L $y $R $y $Z.Acc 1.6
    Add-PxLine $p $L ($y + 3.6) $R ($y + 3.6) $Z.Acc 0.5
    $y += 26
    if ($Z.VrstaNaziv) { Write-PxText $p $Z.VrstaNaziv.ToUpper() $Z.FLab $L $y $W 'C' $Z.Acc2 2.2; $y += (Get-PxH $p $Z.FLab) + 4 }
    Write-PxText $p $p.Opts.Title $Z.FTitle $L $y $W 'C' $Z.Ink
    $y += (Get-PxH $p $Z.FTitle) - 2
    Write-PxText $p "br. $($Z.Num)" $Z.FNum $L $y $W 'C' $Z.Acc2
    $y += (Get-PxH $p $Z.FNum) + 22
    $mid = $L + $W / 2
    $fi = Get-PxFont $p $Z.FH ($Z.D.Size + 1.2) 'I'
    Write-PxText $p 'Kupac' $fi $L $y ($W / 2 - 20) 'L' $Z.Acc2
    $y1 = $y + (Get-PxH $p $fi) + 3
    $y1 += Write-PxCust $p $L $y1 ($W / 2 - 24)
    Write-PxText $p 'Podaci o dokumentu' $fi ($mid + 24) $y ($W / 2 - 24) 'L' $Z.Acc2
    $y2 = $y + (Get-PxH $p $fi) + 3
    $rows = New-Object System.Collections.ArrayList
    foreach ($m in $Z.Meta) { [void]$rows.Add($m) }
    if ($Z.Clerk) { [void]$rows.Add(@('Odgovorno lice', $Z.Clerk)) }
    foreach ($m in $rows) {
        Write-PxText $p $m[0] $Z.FN ($mid + 24) $y2 ($W / 4) 'L' $Z.Muted
        Write-PxText $p $m[1] $Z.FB ($mid + 24) $y2 ($W / 2 - 24) 'R' $Z.Ink
        $y2 += (Get-PxH $p $Z.FN) + 3
    }
    $yb = [Math]::Max($y1, $y2)
    Add-PxLine $p $mid ($y + 2) $mid ($yb - 2) $Z.Line 0.8
    return $yb + 22
}
function Write-PxTopTraka($p, [double]$PW) {
    $Z = $p.X; $L = $p.L; $R = $p.R; $W = $R - $L
    $bh = 158
    Add-PxFill $p 0 0 $PW $bh $Z.Dark
    Add-PxFill $p 0 $bh $PW 3 $Z.Acc
    $x = $L
    if ($p.Opts.Logo -and $null -ne $p.Logo) {
        $iw0 = $(if ($p.Rec) { [double]$p.Logo.W } else { [double]$p.Logo.Width }); $ih0 = $(if ($p.Rec) { [double]$p.Logo.H } else { [double]$p.Logo.Height })
        $sc = [Math]::Min(130 / $iw0, 58 / $ih0); $tw = $iw0 * $sc + 20; $th = $ih0 * $sc + 16
        Add-PxFill $p $L 36 $tw $th '#FFFFFF' ([Math]::Max(4, $Z.R))
        [void](Add-PxLogo $p ($L + 10) 44 ($iw0 * $sc) ($ih0 * $sc) 'L')
        $x = $L + $tw + 16
    }
    [void](Write-PxCompany $p $x 38 ($W * 0.55 - ($x - $L)) 'L' '#FFFFFF' '#C9CED6' 5)
    Write-PxText $p $p.Opts.Title.ToUpper() $Z.FTitle ($L + $W * 0.45) 36 ($W * 0.55) 'R' '#FFFFFF' 2.5
    Write-PxText $p $Z.Num $Z.FNum ($L + $W * 0.45) (36 + (Get-PxH $p $Z.FTitle)) ($W * 0.55) 'R' $Z.AccLight
    if ($Z.VrstaNaziv) { Write-PxText $p $Z.VrstaNaziv $Z.FS ($L + $W * 0.45) (40 + (Get-PxH $p $Z.FTitle) + (Get-PxH $p $Z.FNum)) ($W * 0.55) 'R' '#C9CED6' }
    $y = $bh + 28
    Write-PxText $p 'KUPAC' $Z.FLab $L $y ($W * 0.5) 'L' $Z.Acc 1.1
    $y1 = $y + (Get-PxH $p $Z.FLab) + 3
    $y1 += Write-PxCust $p $L $y1 ($W * 0.5)
    $mx = $L + $W * 0.58; $mw = $W * 0.42
    $rows = New-Object System.Collections.ArrayList
    foreach ($m in $Z.Meta) { [void]$rows.Add($m) }
    if ($Z.Clerk) { [void]$rows.Add(@('Odgovorno lice', $Z.Clerk)) }
    $y2 = $y
    foreach ($m in $rows) {
        Write-PxText $p $m[0] $Z.FN $mx $y2 ($mw / 2) 'L' $Z.Muted
        Write-PxText $p $m[1] $Z.FB $mx $y2 $mw 'R' $Z.Ink
        $y2 += (Get-PxH $p $Z.FN) + 4
        Add-PxLine $p $mx ($y2 - 2) $R ($y2 - 2) $Z.Line 0.6
    }
    return [Math]::Max($y1, $y2) + 22
}
function Write-PxTopStripe($p, [double]$PW) {
    $Z = $p.X; $L = $p.L; $R = $p.R; $W = $R - $L
    $y0 = 46
    $lg = Add-PxLogo $p ($L + $W * 0.5) $y0 ($W * 0.5) 50 'R'
    $ry = $y0 + $(if ($lg[1] -gt 0) { $lg[1] + 8 } else { 0 })
    $ry += Write-PxCompany $p ($L + $W * 0.42) $ry ($W * 0.58) 'R' $Z.Ink $Z.Muted 5
    Write-PxText $p $p.Opts.Title $Z.FTitle $L ($y0 - 6) ($W * 0.55) 'L' $Z.Ink
    $ly = $y0 - 6 + (Get-PxH $p $Z.FTitle) - 4
    Write-PxText $p $Z.Num $Z.FNum $L $ly ($W * 0.55) 'L' $Z.Acc
    $ly += (Get-PxH $p $Z.FNum) + 10
    # oznake (datum, rok, valuta) u zaobljenim poljima
    $px = $L; $ph = (Get-PxH $p $Z.FSB) + 9
    foreach ($m in $Z.Meta) {
        $tw = (Get-PxW $p $m[0] $Z.FS) + (Get-PxW $p $m[1] $Z.FSB) + 30
        if ($px + $tw -gt $L + $W * 0.6 -and $px -gt $L) { $px = $L; $ly += $ph + 6 }
        Add-PxFill $p $px $ly $tw $ph $Z.AccSoft ($ph / 2)
        Write-PxText $p $m[0] $Z.FS ($px + 11) ($ly + 4.5) ($tw - 20) 'L' $Z.AccDeep
        Write-PxText $p $m[1] $Z.FSB ($px + 11) ($ly + 4.5) ($tw - 20) 'R' $Z.AccDeep
        $px += $tw + 6
    }
    $ly += $ph
    $y = [Math]::Max($ly, $ry) + 18
    $cw = $W * 0.56
    $chh = Write-PxCust $p 0 0 ($cw - 40) -Measure
    $hh = $chh + (Get-PxH $p $Z.FLab) + 28
    Add-PxFill $p $L $y $cw $hh $Z.AccSoft2 $Z.R
    Add-PxFill $p $L ($y + 10) 4 ($hh - 20) $Z.Acc 2
    Write-PxText $p 'KUPAC' $Z.FLab ($L + 20) ($y + 11) ($cw - 40) 'L' $Z.Acc 1.1
    [void](Write-PxCust $p ($L + 20) ($y + 13 + (Get-PxH $p $Z.FLab) + 3) ($cw - 40))
    if ($Z.Clerk) { [void](Write-PxLV $p 'Odgovorno lice' $Z.Clerk ($L + $W * 0.62) ($y + 11) ($W * 0.38) 'R') }
    return $y + $hh + 18
}
# zaglavlje druge i sljedecih strana: firma lijevo, dokument i strana desno
function Write-PxTopSmall($p, [double]$PW) {
    $Z = $p.X; $L = $p.L; $R = $p.R; $W = $R - $L
    $dark = ($Z.Zag -eq 'TRAKA')
    if ($dark) { Add-PxFill $p 0 0 $PW 62 $Z.Dark; Add-PxFill $p 0 62 $PW 2.5 $Z.Acc }
    $y = $(if ($dark) { 24 } else { 34 })
    $fc = $(if ($dark) { '#FFFFFF' } else { $Z.Ink }); $mc = $(if ($dark) { '#C9CED6' } else { $Z.Muted })
    Write-PxText $p $Z.CompName $Z.FB $L $y ($W * 0.5) 'L' $fc
    $t = "$($p.Opts.Title) $($Z.Num)"
    $sw = Get-PxW $p "  ·  strana $($p.Page)" $Z.FN
    Write-PxText $p "  ·  strana $($p.Page)" $Z.FN ($R - $sw - 2) $y ($sw + 2) 'R' $mc
    Write-PxText $p $t $Z.FB ($L + $W * 0.4) $y ($W * 0.6 - $sw - 2) 'R' $fc
    if ($dark) { return 86 }
    $y += (Get-PxH $p $Z.FB) + 8
    Add-PxLine $p $L $y $R $y $Z.Line 0.8
    return $y + 14
}

# ---------- tabela stavki ----------
function Get-PrnColsX([double]$left, [double]$width) {
    $spec = @(@('#', 22, 'R'), @('Ident', 64, 'L'), @('Naziv', 0, 'L'), @('Količina', 50, 'R'), @('JM', 28, 'C'), @("Cijena`nsa PDV", 54, 'R'), @("Rabat`n%", 36, 'R'),
              @("Cijena sa`nrab. i PDV", 62, 'R'), @("PDV`n%", 34, 'R'), @("Iznos`nsa PDV", 72, 'R'))
    $fixed = 0; foreach ($s in $spec) { $fixed += $s[1] }
    $x = $left; $cols = @()
    foreach ($s in $spec) { $w = $(if ($s[1] -gt 0) { $s[1] } else { $width - $fixed }); $cols += @{ Head = $s[0]; X = $x; W = $w; A = $s[2] }; $x += $w }
    return $cols
}
function Write-PxTableHead($p, [double]$y) {
    $Z = $p.X; $L = $p.L; $R = $p.R; $W = $R - $L; $F = $Z.FHead
    $lh = Get-PxH $p $F
    $hh = 2 * $lh + 10
    $tc = $Z.Ink
    switch ($Z.Tab) {
        'ZEBRA'  { Add-PxFill $p $L $y $W $hh $Z.AccSoft ([Math]::Min(6, $Z.R)); $tc = $Z.AccDeep }
        'TAMNA'  { Add-PxFill $p $L $y $W $hh $Z.Dark ([Math]::Min(4, $Z.R)); $tc = '#FFFFFF' }
        'PILL'   { Add-PxFill $p $L $y $W $hh $Z.Acc ($hh / 2); $tc = '#FFFFFF' }
        'LINIJE' { $tc = $Z.Muted }
        'DUPLA'  { Add-PxLine $p $L $y $R $y $Z.Acc 0.5; $tc = $Z.Acc }
    }
    foreach ($c in $p.Cols) {
        $parts = $c.Head -split "`n"
        $yy = $y + 5 + $(if ($parts.Count -eq 1) { $lh / 2 } else { 0 })
        $pad = $(if ($Z.Tab -eq 'PILL' -and $c.X -eq $L) { 10 } else { 3 })
        foreach ($pt in $parts) { Write-PxText $p $pt $F ($c.X + $pad) $yy ($c.W - $pad - 4) $c.A $tc; $yy += $lh }
    }
    $y += $hh
    if ($Z.Tab -eq 'LINIJE') { Add-PxLine $p $L ($y + 1) $R ($y + 1) $Z.Ink 1.1 }
    if ($Z.Tab -eq 'DUPLA') { Add-PxLine $p $L ($y + 1) $R ($y + 1) $Z.Acc 1.2; Add-PxLine $p $L ($y + 4) $R ($y + 4) $Z.Acc 0.5 }
    return $y + $(if ($Z.Tab -eq 'DUPLA') { 10 } else { 7 })
}
function Write-PxFooter($p, [double]$PH) {
    $Z = $p.X; $L = $p.L; $R = $p.R; $W = $R - $L
    $y = $PH - 50
    Add-PxLine $p $L $y $R $y $Z.Line 0.7
    Write-PxText $p "$($p.Opts.Title) $($Z.Num)" $Z.FS $L ($y + 7) ($W * 0.6) 'L' $Z.Muted
    $pg = $(if ($p.Total -gt 0) { "Strana $($p.Page) / $([Math]::Max($p.Total, $p.Page))" } else { "Strana $($p.Page)" })
    Write-PxText $p $pg $Z.FS ($L + $W * 0.6) ($y + 7) ($W * 0.4) 'R' $Z.Muted
}

# ---------- rekapitulacija: zbir, slovima, PDV po stopama, napomena ----------
function Write-PxTax($p, [double]$x, [double]$y, [double]$w) {
    $Z = $p.X
    $cx = @($x, ($x + $w * 0.46), ($x + $w * 0.64), ($x + $w * 0.82)); $cw = @(($w * 0.46), ($w * 0.18), ($w * 0.18), ($w * 0.18))
    $heads = @('PDV po stopama', 'Osnovica', 'PDV', 'Vrijednost')
    for ($i = 0; $i -lt 4; $i++) { Write-PxText $p $heads[$i].ToUpper() $Z.FLab $cx[$i] $y ($cw[$i] - 2) $(if ($i -eq 0) { 'L' } else { 'R' }) $Z.Muted 0.6 }
    $y += (Get-PxH $p $Z.FLab) + 3
    Add-PxLine $p $x $y ($x + $w) $y $Z.Line 0.8
    $y += 4
    foreach ($k in $p.D.Tax.Keys) {
        $tx = $p.D.Tax[$k]
        $lbl = $(if ($tx.Rate -eq 0) { 'Oslobođeno PDV-a (0%)' } elseif ($tx.Rate -ge 20) { "Opšta stopa $k%" } else { "Snižena stopa $k%" })
        Write-PxText $p $lbl $Z.FN $cx[0] $y ($cw[0] - 2) 'L' $Z.Ink
        Write-PxText $p ($tx.Osnova.ToString('N2', $PrnEn)) $Z.FN $cx[1] $y ($cw[1] - 2) 'R' $Z.Ink
        Write-PxText $p ($tx.PDV.ToString('N2', $PrnEn)) $Z.FN $cx[2] $y ($cw[2] - 2) 'R' $Z.Ink
        Write-PxText $p ($tx.Vrijednost.ToString('N2', $PrnEn)) $Z.FN $cx[3] $y ($cw[3] - 2) 'R' $Z.Ink
        $y += (Get-PxH $p $Z.FN) + 3
    }
    return $y
}
function Write-PxTotals($p, [double]$y) {
    $Z = $p.X; $L = $p.L; $R = $p.R; $W = $R - $L; $s = $p.D.Sum; $cur = $p.D.Cur
    $n2 = { param($v) ([decimal]$v).ToString('N2', $PrnEn) }
    $rows = @(@('Ukupno', $s.Vrijednost), @('Popust', $s.Popust), @('Osnovica bez PDV-a', $s.Osnovica), @('PDV', $s.PDV))
    $y += 14
    $top = $y
    $bx = $L + $W * 0.57; $bw = $W * 0.43
    $rh = (Get-PxH $p $Z.FN) + 4
    switch ($Z.Zbir) {
        'KARTICA' {
            $th = (Get-PxH $p $Z.FTot) + 14
            $hh = 12 + $rows.Count * $rh + 8 + $th + 6
            Add-PxFill $p $bx $y $bw $hh $Z.Soft $Z.R
            $ry = $y + 12
            foreach ($rw in $rows) { Write-PxText $p $rw[0] $Z.FN ($bx + 16) $ry ($bw * 0.55) 'L' $Z.Muted; Write-PxText $p (& $n2 $rw[1]) $Z.FB ($bx + $bw * 0.45) $ry ($bw * 0.55 - 16) 'R' $Z.Ink; $ry += $rh }
            $ry += 8
            Add-PxFill $p ($bx + 6) $ry ($bw - 12) $th $Z.Acc ([Math]::Max(0, $Z.R - 3))
            Write-PxText $p "Za plaćanje  $cur" $Z.FTotL ($bx + 18) ($ry + ($th - (Get-PxH $p $Z.FTotL)) / 2) ($bw * 0.5) 'L' '#FFFFFF'
            Write-PxText $p (& $n2 $s.ZaPlacanje) $Z.FTot ($bx + $bw * 0.4) ($ry + 7) ($bw * 0.6 - 18) 'R' '#FFFFFF'
            $yr = $y + $hh
        }
        'TRAKA' {
            $ry = $y
            foreach ($rw in $rows) { Write-PxText $p $rw[0] $Z.FN ($bx + 4) $ry ($bw * 0.55) 'L' $Z.Muted; Write-PxText $p (& $n2 $rw[1]) $Z.FB ($bx + $bw * 0.45) $ry ($bw * 0.55 - 14) 'R' $Z.Ink; $ry += $rh }
            $ry += 8
            $th = (Get-PxH $p $Z.FTot) + 18
            Add-PxFill $p $L $ry $W $th $Z.Acc ([Math]::Min(6, $Z.R))
            Write-PxText $p 'ZA PLAĆANJE' $Z.FTotL ($L + 18) ($ry + ($th - (Get-PxH $p $Z.FTotL)) / 2) ($W * 0.5) 'L' '#FFFFFF' 1.6
            Write-PxText $p "$(& $n2 $s.ZaPlacanje)  $cur" $Z.FTot ($L + $W * 0.4) ($ry + 9) ($W * 0.6 - 18) 'R' '#FFFFFF'
            $yr = $ry + $th
            $y = $yr + 14; $top = $y
        }
        default {
            $ry = $y
            foreach ($rw in $rows) { Write-PxText $p $rw[0] $Z.FN ($bx + 4) $ry ($bw * 0.55) 'L' $Z.Muted; Write-PxText $p (& $n2 $rw[1]) $Z.FN ($bx + $bw * 0.45) $ry ($bw * 0.55 - 4) 'R' $Z.Ink; $ry += $rh }
            $ry += 4
            Add-PxLine $p $bx $ry $R $ry $Z.Ink 1.0
            $ry += 7
            $tc = $(if ($Z.Zag -eq 'CENTAR') { $Z.Acc } else { $Z.Ink })
            Write-PxText $p "Za plaćanje ($cur)" $Z.FTotL ($bx + 4) ($ry + 4) ($bw * 0.5) 'L' $tc
            Write-PxText $p (& $n2 $s.ZaPlacanje) $Z.FTot ($bx + $bw * 0.4) $ry ($bw * 0.6 - 4) 'R' $tc
            $ry += (Get-PxH $p $Z.FTot) + 5
            Add-PxLine $p $bx $ry $R $ry $Z.Ink 0.6
            Add-PxLine $p $bx ($ry + 2.6) $R ($ry + 2.6) $Z.Ink 0.6
            $yr = $ry + 4
        }
    }
    # lijevo (kod TRAKA ispod trake): iznos slovima i PDV po stopama
    $lw = $W * 0.52
    $ly = $top
    Write-PxText $p 'IZNOS SLOVIMA' $Z.FLab $L $ly $lw 'L' $Z.Muted 0.9
    $ly += (Get-PxH $p $Z.FLab) + 2
    foreach ($wl in (Split-PxLines $p (ConvertTo-IznosSlovima $s.ZaPlacanje $cur) $Z.FN $lw)) { Write-PxText $p $wl $Z.FN $L $ly $lw 'L' $Z.Ink; $ly += Get-PxH $p $Z.FN }
    $ly += 12
    $ly = Write-PxTax $p $L $ly $lw
    $y = [Math]::Max($yr, $ly) + 20
    if ($p.NoteLinesX.Count -gt 0) {
        Write-PxText $p 'NAPOMENA' $Z.FLab $L $y $W 'L' $Z.Muted 0.9
        $y += (Get-PxH $p $Z.FLab) + 2
        foreach ($ln in $p.NoteLinesX) { Write-PxText $p $ln $Z.FN $L $y $W 'L' $Z.Ink; $y += (Get-PxH $p $Z.FN) }
        $y += 12
    }
    Write-PxText $p "U nalogu za plaćanje navedite poziv na broj: $($Z.Num)" $Z.FS $L $y $W 'L' $Z.Muted
    return $y + 16
}

# ---------- jedna strana u nacrtu (poziva je Invoke-PrnPage) ----------
function Invoke-PrnPageX($e) {
    $p = $state.Prn
    $g = $e.Graphics
    if (-not $p.Rec) {
        $g.PageUnit = [System.Drawing.GraphicsUnit]::Display
        $g.TextRenderingHint = [System.Drawing.Text.TextRenderingHint]::AntiAliasGridFit
        $g.SmoothingMode = [System.Drawing.Drawing2D.SmoothingMode]::AntiAlias
    }
    $p.G = $g
    Initialize-PxDesign $p
    $Z = $p.X
    $PW = [double]$e.PageBounds.Width; $PH = [double]$e.PageBounds.Height
    $p.L = $(if ($Z.Zag -eq 'STRIPE') { 58 } else { 48 }); $p.R = $PW - 48
    $bottom = $PH - 66
    if (-not $p.Cols) { $p.Cols = Get-PrnColsX $p.L ($p.R - $p.L) }
    $c = $p.Cols
    $nc = $c[2]
    $descW = $nc.W + $c[3].W + $c[4].W + $c[5].W - 12
    if (-not $p.Wrapped) {
        foreach ($it in $p.D.Items) {
            $it.NameLinesX = Split-PxLines $p $it.Naziv $Z.FN ($nc.W - 8)
            $it.DescLinesX = $(if ($p.Opts.Opis -and $it.Opis) { Split-PxLines $p $it.Opis $Z.FD $descW } else { @() })
        }
        $p.NoteLinesX = New-Object System.Collections.ArrayList
        if ([string]$p.Opts.Note -and $p.Opts.Note.Trim()) { $p.NoteLinesX = Split-PxLines $p (($p.Opts.Note -replace "`r`n", "`n").Trim()) $Z.FN ($p.R - $p.L) }
        $p.Wrapped = $true
    }
    $p.Page++
    if ($Z.Zag -eq 'STRIPE') { Add-PxFill $p 0 0 16 $PH $Z.Acc; Add-PxFill $p 16 0 5 $PH $Z.AccSoft }
    $y = $(if ($p.Page -gt 1) { Write-PxTopSmall $p $PW } else {
        switch ($Z.Zag) { 'MINIMAL' { Write-PxTopMinimal $p $PW } 'CENTAR' { Write-PxTopCentar $p $PW } 'TRAKA' { Write-PxTopTraka $p $PW } 'STRIPE' { Write-PxTopStripe $p $PW } default { Write-PxTopKartica $p $PW } } })
    if ($p.Row -lt $p.D.Items.Count) { $y = Write-PxTableHead $p $y }
    $startY = $y
    $lhN = (Get-PxH $p $Z.FN) + 1; $lhD = (Get-PxH $p $Z.FD) + 0.5
    $num = { param($v, [int]$d) ([decimal]$v).ToString("N$d", $PrnEn) }
    $zebraOn = (@('ZEBRA', 'TAMNA') -contains $Z.Tab)
    $lineOn = -not $zebraOn
    $zc = $(if ($Z.Tab -eq 'ZEBRA') { $Z.AccSoft2 } else { $Z.Zebra })
    while ($p.Row -lt $p.D.Items.Count) {
        $it = $p.D.Items[$p.Row]
        $odd = ($zebraOn -and $p.Row % 2 -eq 1)
        if ($p.Line -lt 0) {
            $nh = [Math]::Max(1, $it.NameLinesX.Count) * $lhN
            if ($y + $nh + $(if ($it.DescLinesX.Count) { $lhD } else { 0 }) -gt $bottom -and $y -gt $startY) { $e.HasMorePages = $true; Write-PxFooter $p $PH; return }
            $rowH = $nh + 6
            if ($odd) { Add-PxFill $p $p.L ($y - 3) ($p.R - $p.L) $rowH $zc ([Math]::Min(3, $Z.R)) }
            Write-PxText $p ([string]($p.Row + 1)) $Z.FS ($c[0].X) ($y + 0.8) ($c[0].W - 5) 'R' $Z.Muted
            Write-PxText $p $it.Ident $Z.FN ($c[1].X + 3) $y ($c[1].W - 6) 'L' $Z.Ink
            $yy = $y; foreach ($ln in $it.NameLinesX) { Write-PxText $p $ln $Z.FN ($nc.X + 3) $yy ($nc.W - 6) 'L' $Z.Ink; $yy += $lhN }
            Write-PxText $p (& $num $it.Qty 2) $Z.FN ($c[3].X) $y ($c[3].W - 4) 'R' $Z.Ink
            Write-PxText $p $it.JM $Z.FN ($c[4].X) $y ($c[4].W) 'C' $Z.Ink
            Write-PxText $p (& $num $it.Gross 2) $Z.FN ($c[5].X) $y ($c[5].W - 4) 'R' $Z.Ink
            Write-PxText $p $(if ($it.Rabat -ne 0) { & $num $it.Rabat 2 } else { '-' }) $Z.FN ($c[6].X) $y ($c[6].W - 4) 'R' $(if ($it.Rabat -ne 0) { $Z.Ink } else { $Z.Muted })
            Write-PxText $p (& $num $it.GrossNet 2) $Z.FN ($c[7].X) $y ($c[7].W - 4) 'R' $Z.Ink
            Write-PxText $p (& $num $it.Vat 0) $Z.FN ($c[8].X) $y ($c[8].W - 4) 'R' $Z.Ink
            Write-PxText $p (& $num $it.Pay 2) $Z.FB ($c[9].X) $y ($c[9].W - 4) 'R' $Z.Ink
            $y += $nh + 2
            $p.Line = 0
        }
        while ($p.Line -lt $it.DescLinesX.Count) {
            if ($y + $lhD -gt $bottom -and $y -gt $startY) { $e.HasMorePages = $true; Write-PxFooter $p $PH; return }
            if ($odd) { Add-PxFill $p $p.L ($y - 1) ($p.R - $p.L) ($lhD + 1) $zc 0 }
            Write-PxText $p $it.DescLinesX[$p.Line] $Z.FD ($nc.X + 8) $y $descW 'L' $Z.Muted
            $y += $lhD; $p.Line++
        }
        $y += $(if ($it.DescLinesX.Count) { 7 } else { 3 })
        if ($lineOn) { Add-PxLine $p $p.L ($y - 2) $p.R ($y - 2) $Z.Line 0.6 }
        $y += 2
        $p.Row++; $p.Line = -1
    }
    $need = 185 + $(if ($Z.Zbir -eq 'TRAKA') { 60 } else { 0 }) + 17 * $p.D.Tax.Count + 15 * $p.NoteLinesX.Count + $(if ($p.NoteLinesX.Count) { 30 } else { 0 })
    if (-not $p.TotalsDone) {
        if ($y + $need -gt $bottom -and $y -gt $startY) { $e.HasMorePages = $true; Write-PxFooter $p $PH; return }
        $y = Write-PxTotals $p $y
        $p.TotalsDone = $true
    }
    Write-PxFooter $p $PH
    $e.HasMorePages = $false
}

# ---------- pregled u prozoru: prva strana kao slika ----------
# $pxW = sirina slike u pikselima; slika je 1/100 inca po jedinici (kao stampac), umanjena na $pxW
function New-PrnPageBitmap($data, $opts, [int]$pxW) {
    Initialize-PrnState $data $opts
    $pw = 827; $ph = 1169
    $sc = $pxW / $pw
    $bmp = New-Object System.Drawing.Bitmap($pxW, [int][Math]::Round($ph * $sc))
    $bmp.SetResolution(100, 100)
    $g = [System.Drawing.Graphics]::FromImage($bmp)
    try {
        $g.Clear([System.Drawing.Color]::White)
        $g.ScaleTransform([single]$sc, [single]$sc)
        $e = @{ Graphics = $g; PageBounds = (New-Object System.Drawing.Rectangle(0, 0, $pw, $ph)); HasMorePages = $false }
        Invoke-PrnPage $e
    } finally {
        $g.Dispose()
        if ($state.Prn.Logo) { try { $state.Prn.Logo.Dispose() } catch { } }
        Clear-PxCache
    }
    return $bmp
}
function ConvertTo-PrnImageSource($bmp, [int]$w = 0) {
    $src = $bmp
    if ($w -gt 0 -and $w -lt $bmp.Width) {
        $h = [int][Math]::Round($bmp.Height * $w / $bmp.Width)
        $src = New-Object System.Drawing.Bitmap($w, $h)
        $g = [System.Drawing.Graphics]::FromImage($src)
        $g.InterpolationMode = [System.Drawing.Drawing2D.InterpolationMode]::HighQualityBicubic
        $g.DrawImage($bmp, 0, 0, $w, $h); $g.Dispose()
    }
    $ms = New-Object IO.MemoryStream
    $src.Save($ms, [System.Drawing.Imaging.ImageFormat]::Png)
    if (-not [object]::ReferenceEquals($src, $bmp)) { $src.Dispose() }
    $ms.Position = 0
    $bi = New-Object System.Windows.Media.Imaging.BitmapImage
    $bi.BeginInit(); $bi.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad; $bi.StreamSource = $ms; $bi.EndInit(); $bi.Freeze()
    $ms.Dispose()
    return $bi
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
    $x = @{ Win = $w; Data = $data; Design = 'KLASIK'; Accent = ''; Font = ''; Big = @{}; MiniDone = @{}; Cards = @{}; AccBtns = @{}; FontIds = @(''); Filling = $false }
    foreach ($n in @('PrnTitle', 'PrnNote', 'PrnDesc', 'PrnLogo', 'PrnOpen', 'PrnInfo', 'PrnStatus', 'PrnPreview', 'PrnPrint', 'PrnPdf', 'PrnCompHint',
                     'PrnDesignPanel', 'PrnDesigns', 'PrnAccentRow', 'PrnAccents', 'PrnDesignInfo', 'PrnRemember', 'PrnPrevCol', 'PrnPrevBd', 'PrnPrevImg', 'PrnPrevWait', 'PrnPrevCap',
                     'PrnDesignsScroll', 'PrnFontRow', 'PrnFont', 'PrnFontNote')) { $x[$n] = $w.FindName($n) }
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
    if ($data.Kind -eq 'P') {                                                  # popis (pejzaz, 13 kolona) ostaje u klasicnom izgledu
        Show-Visible $x.PrnDesignPanel $false; Show-Visible $x.PrnPrevCol $false; $w.Width = 640
    } else {
        $all = Get-PrnDesigns -Reload                                          # i svoji nacrti pored config.ini (izmjena bez ponovnog pokretanja)
        $vr = ([string]$data.H['Vrsta']).Trim()
        $map = Get-PrnDesignMap
        if ($map.ContainsKey($vr) -and $all.Contains($map[$vr].Id)) { $x.Design = $map[$vr].Id; $x.Accent = $map[$vr].Akcent; $x.Font = [string]$map[$vr].Font }
        Initialize-PrnDesignUi $x
        $x.PrnPrevBd.Add_MouseLeftButtonUp({ Invoke-PrnAction 'preview' })
        $redo = { $xx = $state.PrnDlg; if ($null -eq $xx) { return }; $xx.Big = @{}; Update-PrnPreviewBig $xx }
        $x.PrnDesc.Add_Click($redo); $x.PrnLogo.Add_Click($redo)
        $x.PrnTitle.Add_LostFocus($redo); $x.PrnNote.Add_LostFocus($redo)
        $w.Add_ContentRendered({ Update-PrnPreviewAll $state.PrnDlg })
    }
    $x.PrnPreview.Add_Click({ Invoke-PrnAction 'preview' })
    $x.PrnPrint.Add_Click({ Invoke-PrnAction 'print' })
    $x.PrnPdf.Add_Click({ Invoke-PrnAction 'pdf' })
    [void]$w.ShowDialog()
    $state.PrnDlg = $null
}
# kartice nacrta (slicica prve strane, naziv, opis), boje i "Uvijek ovaj izgled za vrstu"
function Initialize-PrnDesignUi($x) {
    $all = Get-PrnDesigns
    $x.PrnDesigns.Children.Clear(); $x.Cards = @{}
    foreach ($id in $all.Keys) {
        $d = $all[$id]
        $b = New-Object System.Windows.Controls.Border
        $b.CornerRadius = New-Object System.Windows.CornerRadius(8); $b.BorderThickness = New-Object System.Windows.Thickness(1.5)
        $b.Padding = New-Object System.Windows.Thickness(7, 6, 8, 6); $b.Margin = New-Object System.Windows.Thickness(0, 0, 8, 8)
        $b.Cursor = [System.Windows.Input.Cursors]::Hand; $b.Tag = $id
        $b.ToolTip = $(if ($d.Opis) { [string]$d.Opis } else { [string]$d.Naziv })
        $g = New-Object System.Windows.Controls.Grid
        $c0 = New-Object System.Windows.Controls.ColumnDefinition; $c0.Width = [System.Windows.GridLength]::Auto
        $c1 = New-Object System.Windows.Controls.ColumnDefinition; $c1.Width = New-Object System.Windows.GridLength(1, 'Star')
        [void]$g.ColumnDefinitions.Add($c0); [void]$g.ColumnDefinitions.Add($c1)
        $fr = New-Object System.Windows.Controls.Border
        $fr.Width = 40; $fr.Height = 56; $fr.Background = [System.Windows.Media.Brushes]::White; $fr.BorderThickness = New-Object System.Windows.Thickness(1)
        $fr.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush'); $fr.VerticalAlignment = 'Center'
        $im = New-Object System.Windows.Controls.Image; $im.Stretch = 'Uniform'
        [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($im, [System.Windows.Media.BitmapScalingMode]::HighQuality)
        $fr.Child = $im
        $sp = New-Object System.Windows.Controls.StackPanel; $sp.Margin = New-Object System.Windows.Thickness(9, 0, 0, 0); $sp.VerticalAlignment = 'Center'
        [System.Windows.Controls.Grid]::SetColumn($sp, 1)
        $t1 = New-Object System.Windows.Controls.TextBlock; $t1.Text = [string]$d.Naziv; $t1.FontSize = 12.5; $t1.FontWeight = [System.Windows.FontWeights]::SemiBold; $t1.TextTrimming = 'CharacterEllipsis'
        $t2 = New-Object System.Windows.Controls.TextBlock; $t2.FontSize = 10.5; $t2.TextWrapping = 'Wrap'; $t2.TextTrimming = 'CharacterEllipsis'; $t2.MaxHeight = 29
        $zg = @{ KARTICA = 'Kartice'; MINIMAL = 'Prozračan'; CENTAR = 'Centriran'; TRAKA = 'Tamna traka'; STRIPE = 'Traka uz ivicu' }
        $tb = @{ ZEBRA = 'osjenčeni redovi'; LINIJE = 'tanke linije'; TAMNA = 'tamno zaglavlje'; PILL = 'zaobljeno zaglavlje'; DUPLA = 'dupla linija' }
        $t2.Text = $(if ($id -eq 'KLASIK') { 'Dosadašnji izgled' } elseif ($d.Own) { "Vaš nacrt · $($zg[$d.Zag])" } else { "$($zg[$d.Zag]) · $($tb[$d.Tab])" })
        $t2.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$sp.Children.Add($t1); [void]$sp.Children.Add($t2)
        [void]$g.Children.Add($fr); [void]$g.Children.Add($sp)
        $b.Child = $g
        $b.Add_MouseLeftButtonUp({ param($s, $e) Select-PrnDesign $state.PrnDlg ([string]$s.Tag) })
        $x.Cards[$id] = @{ Bd = $b; Img = $im }
        [void]$x.PrnDesigns.Children.Add($b)
    }
    $x.PrnAccents.Children.Clear(); $x.AccBtns = @{}
    foreach ($hx in $PrnAccents.Keys) {
        $ring = New-Object System.Windows.Controls.Border                    # krug: fiksna sirina = visina, ugao = pola
        $ring.Width = 26; $ring.Height = 26; $ring.CornerRadius = New-Object System.Windows.CornerRadius(13); $ring.BorderThickness = New-Object System.Windows.Thickness(2)
        $ring.Margin = New-Object System.Windows.Thickness(0, 0, 5, 0); $ring.Background = [System.Windows.Media.Brushes]::Transparent
        $ring.Cursor = [System.Windows.Input.Cursors]::Hand; $ring.ToolTip = $PrnAccents[$hx]; $ring.Tag = $hx
        $dot = New-Object System.Windows.Controls.Border
        $dot.Width = 18; $dot.Height = 18; $dot.CornerRadius = New-Object System.Windows.CornerRadius(9); $dot.HorizontalAlignment = 'Center'; $dot.VerticalAlignment = 'Center'
        $dot.Background = New-CerBrush $hx
        $ring.Child = $dot
        $ring.Add_MouseLeftButtonUp({ param($s, $e) Select-PrnAccent $state.PrnDlg ([string]$s.Tag) })
        $x.AccBtns[$hx] = $ring
        [void]$x.PrnAccents.Children.Add($ring)
    }
    # 4.6.0: font po izboru
    $x.Filling = $true
    $x.PrnFont.Items.Clear(); $x.FontIds = @('')
    [void]$x.PrnFont.Items.Add('Iz nacrta')
    foreach ($fn in (Get-PrnFontList $false)) { [void]$x.PrnFont.Items.Add($(if ($PrnFonts[$fn].Opis) { [string]$PrnFonts[$fn].Opis } else { $fn })); $x.FontIds += $fn }
    $x.PrnFont.SelectedIndex = [Math]::Max(0, [Array]::IndexOf([string[]]$x.FontIds, [string]$x.Font))
    if ($x.PrnFont.SelectedIndex -eq 0) { $x.Font = '' }
    $x.Filling = $false
    $x.PrnFont.Add_SelectionChanged({
        $xx = $state.PrnDlg; if ($null -eq $xx -or $xx.Filling -or $xx.PrnFont.SelectedIndex -lt 0) { return }
        $xx.Font = [string]$xx.FontIds[$xx.PrnFont.SelectedIndex]
        Update-PrnDesignUi $xx; Update-PrnPreviewBig $xx
    })
    $x.PrnRemember.Add_Click({ Save-PrnRemember $state.PrnDlg })
    Update-PrnDesignUi $x
}
function Get-PrnCurAccent($x) {
    if ($null -eq $x -or $x.Design -eq 'KLASIK') { return '' }
    if ($x.Accent) { return $x.Accent }
    $d = (Get-PrnDesigns)[$x.Design]
    return $(if ($null -ne $d) { [string]$d.Akcent } else { '' })
}
function Update-PrnDesignUi($x) {
    $all = Get-PrnDesigns
    foreach ($id in $x.Cards.Keys) {
        $b = $x.Cards[$id].Bd
        $on = ($id -eq $x.Design)
        $b.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, $(if ($on) { 'AccentBrush' } else { 'CardStrokeBrush' }))
        $b.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, $(if ($on) { 'AccentSoftBrush' } else { 'CardBrush' }))
    }
    $cur = Get-PrnCurAccent $x
    Show-Visible $x.PrnAccentRow ($x.Design -ne 'KLASIK'); Show-Visible $x.PrnFontRow ($x.Design -ne 'KLASIK')
    $x.PrnFontNote.Text = $(if ($x.Design -eq 'KLASIK') { '' } elseif ($x.Font) { '' } else { "nacrt: $([string]$all[$x.Design].Font)" })
    if ($x.Cards.ContainsKey($x.Design)) { try { $x.Cards[$x.Design].Bd.BringIntoView() } catch { } }
    foreach ($hx in $x.AccBtns.Keys) {
        $r = $x.AccBtns[$hx]
        if ($hx -eq $cur) { $r.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'TextBrush') } else { $r.BorderBrush = [System.Windows.Media.Brushes]::Transparent }
    }
    $d = $all[$x.Design]
    $x.PrnDesignInfo.Text = $(if ($x.Design -eq 'KLASIK') { 'Klasičan: dosadašnji izgled, bez ikakvih promjena.' }
        else { "$($d.Naziv): $($d.Opis)$(if ($d.Own) { ' (nacrt iz nacrti-ispisa.xml pored config.ini)' })" })
    $vr = ([string]$x.Data.H['Vrsta']).Trim(); $vn = ([string]$x.Data.H['VrstaNaziv']).Trim()
    $map = Get-PrnDesignMap
    $x.PrnRemember.Content = "Uvijek ovaj izgled za vrstu $vr$(if ($vn) { ' · ' + $vn })"
    if ($x.Design -eq 'KLASIK') {
        $x.PrnRemember.IsChecked = (-not $map.ContainsKey($vr))
        $x.PrnRemember.IsEnabled = $map.ContainsKey($vr)                    # Klasican je podrazumijevan - samo vracanje sa zapamcenog
    } else {
        $x.PrnRemember.IsEnabled = $true
        $x.PrnRemember.IsChecked = ($map.ContainsKey($vr) -and $map[$vr].Id -eq $x.Design -and ((-not $map[$vr].Akcent) -or $map[$vr].Akcent -eq $cur) -and [string]$map[$vr].Font -eq [string]$x.Font)
    }
}
function Select-PrnDesign($x, [string]$id) {
    if ($null -eq $x -or $x.Design -eq $id) { return }
    $x.Design = $id; $x.Accent = ''
    $map = Get-PrnDesignMap; $vr = ([string]$x.Data.H['Vrsta']).Trim()
    if ($map.ContainsKey($vr) -and $map[$vr].Id -eq $id) { $x.Accent = $map[$vr].Akcent }
    Update-PrnDesignUi $x
    Update-PrnPreviewBig $x
}
function Select-PrnAccent($x, [string]$hx) {
    if ($null -eq $x -or $x.Design -eq 'KLASIK') { return }
    $x.Accent = $hx
    Update-PrnDesignUi $x
    Update-PrnPreviewBig $x
}
function Save-PrnRemember($x) {
    if ($null -eq $x) { return }
    $vr = ([string]$x.Data.H['Vrsta']).Trim()
    $on = ($x.PrnRemember.IsChecked -eq $true)
    $d = (Get-PrnDesigns)[$x.Design]
    $ok = $(if ($on -and $x.Design -ne 'KLASIK') { Set-PrnDesignFor $vr $x.Design (Get-PrnCurAccent $x) ([string]$x.Font) } else { Set-PrnDesignFor $vr '' '' })
    if (-not $ok) { Set-Msg $x.PrnStatus 'Izbor se ne može upisati u config.ini.' 'err'; Update-PrnDesignUi $x; return }
    Set-Msg $x.PrnStatus $(if ($on -and $x.Design -ne 'KLASIK') { "Vrsta $vr ubuduće se otvara u izgledu $($d.Naziv)$(if ($x.Font) { ', font ' + $x.Font })." } else { "Vrsta $vr se ubuduće ispisuje u klasičnom (dosadašnjem) izgledu." }) 'ok'
    Update-PrnDesignUi $x
}
# velika slika prve strane izabranog nacrta (kes po nacrtu i boji) i mala slicica u kartici
function Update-PrnPreviewBig($x) {
    if ($null -eq $x -or $null -eq $x.PrnPrevImg) { return }
    $id = $x.Design; $acc = Get-PrnCurAccent $x; $k = "$id|$acc|$($x.Font)"
    if (-not $x.Big.ContainsKey($k)) {
        $x.PrnPrevWait.Text = 'Pripremam pregled...'; $x.PrnPrevWait.Visibility = 'Visible'; $x.PrnPrevImg.Opacity = 0.35
        Flush-UI $x.Win
        try {
            $o = Get-PrnOpts; $o.Design = $id; $o.Accent = $acc; $o.Font = [string]$x.Font
            $bmp = New-PrnPageBitmap $x.Data $o 660
            try { $x.Big[$k] = ConvertTo-PrnImageSource $bmp; if ($x.Cards.ContainsKey($id)) { $x.Cards[$id].Img.Source = ConvertTo-PrnImageSource $bmp 96; $x.MiniDone[$id] = $true } }
            finally { $bmp.Dispose() }
        } catch {
            $x.PrnPrevImg.Opacity = 1; $x.PrnPrevWait.Text = 'Pregled se ne može napraviti: ' + $_.Exception.Message; return
        }
    }
    $x.PrnPrevImg.Source = $x.Big[$k]; $x.PrnPrevImg.Opacity = 1
    $x.PrnPrevWait.Visibility = 'Collapsed'
}
function Update-PrnPreviewAll($x) {
    if ($null -eq $x) { return }
    Update-PrnPreviewBig $x
    foreach ($id in @((Get-PrnDesigns).Keys)) {
        if ($x.MiniDone[$id] -or -not $x.Cards.ContainsKey($id)) { continue }
        Flush-UI $x.Win
        if ($null -eq $state.PrnDlg) { return }                                # prozor zatvoren u medjuvremenu
        try {
            $o = Get-PrnOpts; $o.Design = $id; $o.Accent = ''; $o.Font = ''
            $bmp = New-PrnPageBitmap $x.Data $o 200
            try { $x.Cards[$id].Img.Source = ConvertTo-PrnImageSource $bmp 96 } finally { $bmp.Dispose() }
        } catch { }
        $x.MiniDone[$id] = $true
    }
}
function Get-PrnOpts {
    $x = $state.PrnDlg
    $dsg = $(if ($x.Data.Kind -eq 'P' -or -not $x.Design) { 'KLASIK' } else { [string]$x.Design })
    return @{ Title = $(if ($x.PrnTitle.Text.Trim()) { $x.PrnTitle.Text.Trim() } else { $x.Data.Title }); Note = $x.PrnNote.Text
              Opis = ($x.PrnDesc.IsChecked -eq $true); Logo = ($x.PrnLogo.IsChecked -eq $true); Diff = ($x.PrnDesc.IsChecked -eq $true)
              Design = $dsg; Accent = (Get-PrnCurAccent $x); Font = $(if ($dsg -eq 'KLASIK') { '' } else { [string]$x.Font }) }
}
function Get-PrnDesignNote($opts) { if (-not $opts.Design -or $opts.Design -eq 'KLASIK') { return '' }; $d = (Get-PrnDesigns)[$opts.Design]; return ", nacrt $(if ($d) { $d.Naziv } else { $opts.Design })$(if ($opts.Font) { ', font ' + $opts.Font })" }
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
                Write-AuditLog "STAMPA  $($opts.Title) $num -> $($pd.PrinterSettings.PrinterName) ($($state.Prn.Total) str.$(Get-PrnDesignNote $opts))"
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
                Write-AuditLog "PDF     $($opts.Title) $num -> $path ($($state.Prn.Total) str.$(Get-PrnDesignNote $opts))"
                Set-Msg $x.PrnStatus "PDF je sačuvan: $path ($($state.Prn.Total) stranica)." 'ok'
                if ($x.PrnOpen.IsChecked -eq $true) { try { Start-Process -FilePath $path } catch { } }
            }
        }
    } catch {
        Set-Msg $x.PrnStatus ('Greška pri ispisu: ' + $_.Exception.Message) 'err'
    } finally {
        if ($state.Prn.Logo) { try { $state.Prn.Logo.Dispose() } catch { } }
        Clear-PxCache                                                          # 4.3.0: fontovi i cetke nacrta
    }
}
