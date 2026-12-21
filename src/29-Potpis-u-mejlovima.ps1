
# =====================================================================
#  POTPIS U MEJLOVIMA (Cer IT 3.12): obican editor (WPF RichTextBox, kao WordPad), lijepljenje iz Worda (RTF)
# =====================================================================
# U bazi: _Izvjestaji_Postavke.acPotpisHtml / anPotpis - potpis za mejl (pravi ga aplikacija iz dokumenta editora);
# _Izvjestaji_PotpisSlike - slike potpisa (cid, salju se uz mejl) i red '__dokument__' = dokument editora (XamlPackage),
# da se potpis sutra otvori i uredjuje isto kao danas. Server salje samo slike na koje upucuje mejl (red dokumenta ne).
# 3.63.0: u istom prozoru logo na karticama analitike i baneri (promocije) na kraju potpisa - opis kod Build-SigBanners.
$sigXaml = Get-CerText 'xaml\potpis.xaml'
$SigMaxBytes = 1MB                                   # ukupno slika u potpisu (ide uz svaki mejl)
$SigDocCid   = '__dokument__'
$SigDocType  = 'application/vnd.ms-wpf.xamlpackage'
# Napomena na kraju svakog mejla: _Izvjestaji_Postavke.acNapomena (NULL = ovaj tekst) i anNapomena; isti tekst je u Posalji-Izvjestaje.ps1
$SigNoteDefault = 'Napomena: Ovaj izvještaj je automatski generisan i poslat sa adrese {adresa} koja služi isključivo za slanje obavještenja i ne prima odgovore. Ukoliko imate pitanja u vezi sa podacima u izvještaju ili vam je potrebna tehnička podrška, molimo vas da se obratite našem IT timu.'
$SigInv = [Globalization.CultureInfo]::InvariantCulture

# Vrsta slike po prvim bajtovima
function Get-SigMime($b) {
    if (-not ($b -is [byte[]]) -or $b.Length -lt 4) { return '' }
    if ($b[0] -eq 0x89 -and $b[1] -eq 0x50) { return 'image/png' }
    if ($b[0] -eq 0xFF -and $b[1] -eq 0xD8) { return 'image/jpeg' }
    if ($b[0] -eq 0x47 -and $b[1] -eq 0x49) { return 'image/gif' }
    return ''
}
# Slika za mejl: PNG; fotografija bez providnosti, ako je PNG velik, kao JPEG (manji mejl)
function ConvertTo-SigImageBytes($src) {
    $png = [System.Windows.Media.Imaging.PngBitmapEncoder]::new()
    $png.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($src))
    $ms = [IO.MemoryStream]::new(); $png.Save($ms); $b = $ms.ToArray()
    $alpha = @('Bgra32', 'Pbgra32', 'Prgba64', 'Rgba64', 'Rgba128Float', 'Prgba128Float') -contains [string]$src.Format
    if (-not $alpha -and $b.Length -gt 60KB) {
        $jpg = [System.Windows.Media.Imaging.JpegBitmapEncoder]::new(); $jpg.QualityLevel = 90
        $jpg.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($src))
        $mj = [IO.MemoryStream]::new(); $jpg.Save($mj)
        if ($mj.Length -lt $b.Length) { $b = $mj.ToArray() }
    }
    return , $b
}
# Slika u potpis; ista slika dva puta = jedan cid. Vraca cid.
function Add-SigImage([byte[]]$bytes, [string]$name) {
    $s = $state.Sig
    foreach ($im in $s.Images) {
        if ($im.Bytes.Length -eq $bytes.Length -and [Convert]::ToBase64String([byte[]]$im.Bytes) -eq [Convert]::ToBase64String($bytes)) { return $im.Cid }
    }
    $cid = "potpis{0}.{1}@cerovo" -f ($s.Images.Count + 1), [Guid]::NewGuid().ToString('N').Substring(0, 8)
    [void]$s.Images.Add(@{ Cid = $cid; Type = (Get-SigMime $bytes); Bytes = $bytes; Name = $name })
    return $cid
}

# ---------- dokument editora -> mejl (HTML se pravi ovdje i nigdje se ne prikazuje) ----------
function Get-SigHex($brush) {
    if ($brush -is [System.Windows.Media.SolidColorBrush]) {
        $c = $brush.Color
        if ($c.A -eq 0) { return '' }
        return ('#{0:X2}{1:X2}{2:X2}' -f $c.R, $c.G, $c.B)
    }
    return ''
}
function Format-SigPx([double]$v) { if ([double]::IsNaN($v) -or [double]::IsInfinity($v)) { $v = 0 }; return ([Math]::Round($v, 1)).ToString($SigInv) + 'px' }
function Format-SigPt([double]$px) { return ([Math]::Round($px * 0.75 * 2) / 2).ToString($SigInv) + 'pt' }
function ConvertTo-SigHtmlText([string]$t) {
    $h = [System.Net.WebUtility]::HtmlEncode($t)
    $h = $h.Replace("`t", '&nbsp;&nbsp;&nbsp;&nbsp;').Replace('  ', ' &nbsp;')
    if ($h.StartsWith(' ')) { $h = '&nbsp;' + $h.Substring(1) }
    return $h
}
# Stil teksta: stvarne vrijednosti (nasljedjene od pasusa i dokumenta); podvlacenje i pozadina sa roditelja (Span, Hyperlink)
function Get-SigRunCss($r) {
    $css = New-Object System.Collections.ArrayList
    $ff = ([string]$r.FontFamily.Source -split ',')[0].Trim()
    if ($ff) { [void]$css.Add("font-family:'$ff',Arial,sans-serif") }
    [void]$css.Add('font-size:' + (Format-SigPt $r.FontSize))
    $col = Get-SigHex $r.Foreground; if ($col) { [void]$css.Add("color:$col") }
    if ($r.FontWeight.ToOpenTypeWeight() -ge 600) { [void]$css.Add('font-weight:bold') }
    if ($r.FontStyle -ne [System.Windows.FontStyles]::Normal) { [void]$css.Add('font-style:italic') }
    $dec = New-Object System.Collections.ArrayList; $bg = ''
    $e = $r
    while ($e -is [System.Windows.Documents.Inline]) {
        foreach ($d in @($e.TextDecorations)) {
            if ($null -eq $d) { continue }
            if ([string]$d.Location -eq 'Underline') { [void]$dec.Add('underline') } elseif ([string]$d.Location -eq 'Strikethrough') { [void]$dec.Add('line-through') }
        }
        if (-not $bg) { $bg = Get-SigHex $e.Background }
        $e = $e.Parent
    }
    if ($dec.Count) { [void]$css.Add('text-decoration:' + ((@($dec) | Select-Object -Unique) -join ' ')) }
    if ($bg) { [void]$css.Add("background-color:$bg") }
    return ($css -join ';')
}
function Get-SigImgHtml($img, [bool]$block) {
    $src = $img.Source
    if ($src -isnot [System.Windows.Media.Imaging.BitmapSource]) { return '' }
    $w = [double]$img.Width; $h = [double]$img.Height
    $ratio = $(if ($src.PixelWidth -gt 0) { [double]$src.PixelHeight / $src.PixelWidth } else { 1.0 })
    if (([double]::IsNaN($w) -or $w -le 0) -and ([double]::IsNaN($h) -or $h -le 0)) { $w = $img.ActualWidth; $h = $img.ActualHeight }
    if ([double]::IsNaN($w) -or $w -le 0) { $w = $(if (-not [double]::IsNaN($h) -and $h -gt 0) { $h / $ratio } else { $src.Width }) }
    if ([double]::IsNaN($h) -or $h -le 0) { $h = $w * $ratio }
    $bytes = ConvertTo-SigImageBytes $src
    $cid = Add-SigImage $bytes ("slika{0}" -f ($state.Sig.Images.Count + 1))
    return ('<img src="cid:{0}" width="{1}" height="{2}" alt="" style="border:0;{3}">' -f $cid, [int][Math]::Round($w), [int][Math]::Round($h), $(if ($block) { 'display:block' } else { 'vertical-align:bottom' }))
}
function Add-SigInlines($sb, $inlines) {
    foreach ($i in @($inlines)) {
        if ($i -is [System.Windows.Documents.Run]) {
            if ($i.Text) { [void]$sb.Append('<span style="' + (Get-SigRunCss $i) + '">' + (ConvertTo-SigHtmlText $i.Text) + '</span>') }
        } elseif ($i -is [System.Windows.Documents.LineBreak]) {
            [void]$sb.Append('<br>')
        } elseif ($i -is [System.Windows.Documents.Hyperlink]) {
            $href = $(if ($i.NavigateUri) { [string]$i.NavigateUri.OriginalString } else { '' })
            if ($href) { [void]$sb.Append('<a href="' + [System.Net.WebUtility]::HtmlEncode($href) + '" style="color:' + $(if (Get-SigHex $i.Foreground) { Get-SigHex $i.Foreground } else { '#0563C1' }) + '">') }
            Add-SigInlines $sb $i.Inlines
            if ($href) { [void]$sb.Append('</a>') }
        } elseif ($i -is [System.Windows.Documents.InlineUIContainer]) {
            if ($i.Child -is [System.Windows.Controls.Image]) { [void]$sb.Append((Get-SigImgHtml $i.Child $false)) }
        } elseif ($i -is [System.Windows.Documents.Span]) {
            Add-SigInlines $sb $i.Inlines
        }
    }
}
function Add-SigBlocks($sb, $blocks) {
    foreach ($b in @($blocks)) {
        if ($b -is [System.Windows.Documents.Paragraph]) {
            $m = $b.Margin
            $st = New-Object System.Collections.ArrayList
            [void]$st.Add(('margin:{0} {1} {2} {3}' -f (Format-SigPx $m.Top), (Format-SigPx $m.Right), (Format-SigPx $m.Bottom), (Format-SigPx $m.Left)))
            switch ([string]$b.TextAlignment) { 'Center' { [void]$st.Add('text-align:center') } 'Right' { [void]$st.Add('text-align:right') } 'Justify' { [void]$st.Add('text-align:justify') } }
            if (-not [double]::IsNaN($b.LineHeight) -and $b.LineHeight -gt 0) { [void]$st.Add('line-height:' + (Format-SigPx $b.LineHeight)) }
            if ($b.TextIndent -ne 0 -and -not [double]::IsNaN($b.TextIndent)) { [void]$st.Add('text-indent:' + (Format-SigPx $b.TextIndent)) }
            [void]$sb.Append('<p style="' + ($st -join ';') + '">')
            $start = $sb.Length
            Add-SigInlines $sb $b.Inlines
            if ($sb.Length -eq $start) { [void]$sb.Append('<span style="font-size:' + (Format-SigPt $b.FontSize) + '">&nbsp;</span>') }
            [void]$sb.Append('</p>')
        } elseif ($b -is [System.Windows.Documents.List]) {
            $tag = $(if (@('Decimal', 'LowerLatin', 'UpperLatin', 'LowerRoman', 'UpperRoman') -contains [string]$b.MarkerStyle) { 'ol' } else { 'ul' })
            [void]$sb.Append("<$tag style=`"margin:0 0 0 24px;padding:0`">")
            foreach ($li in $b.ListItems) { [void]$sb.Append('<li>'); Add-SigBlocks $sb $li.Blocks; [void]$sb.Append('</li>') }
            [void]$sb.Append("</$tag>")
        } elseif ($b -is [System.Windows.Documents.Table]) {
            [void]$sb.Append('<table cellpadding="0" cellspacing="0" border="0" style="border-collapse:collapse">')
            foreach ($g in $b.RowGroups) {
                foreach ($row in $g.Rows) {
                    [void]$sb.Append('<tr>')
                    $ci = 0
                    foreach ($cell in $row.Cells) {
                        $cs = New-Object System.Collections.ArrayList
                        [void]$cs.Add('vertical-align:top')
                        $p = $cell.Padding
                        [void]$cs.Add(('padding:{0} {1} {2} {3}' -f (Format-SigPx $p.Top), (Format-SigPx $p.Right), (Format-SigPx $p.Bottom), (Format-SigPx $p.Left)))
                        $bc = Get-SigHex $cell.BorderBrush; $bt = $cell.BorderThickness
                        if ($bc) {
                            foreach ($side in @(@('top', $bt.Top), @('right', $bt.Right), @('bottom', $bt.Bottom), @('left', $bt.Left))) {
                                if ($side[1] -gt 0) { [void]$cs.Add(('border-{0}:{1} solid {2}' -f $side[0], (Format-SigPx $side[1]), $bc)) }
                            }
                        }
                        if ($ci -lt $b.Columns.Count -and $b.Columns[$ci].Width.IsAbsolute) { [void]$cs.Add('width:' + (Format-SigPx $b.Columns[$ci].Width.Value)) }
                        $span = ''
                        if ($cell.ColumnSpan -gt 1) { $span += ' colspan="' + $cell.ColumnSpan + '"' }
                        if ($cell.RowSpan -gt 1) { $span += ' rowspan="' + $cell.RowSpan + '"' }
                        [void]$sb.Append('<td' + $span + ' style="' + ($cs -join ';') + '">')
                        Add-SigBlocks $sb $cell.Blocks
                        [void]$sb.Append('</td>')
                        $ci += [Math]::Max(1, $cell.ColumnSpan)
                    }
                    [void]$sb.Append('</tr>')
                }
            }
            [void]$sb.Append('</table>')
        } elseif ($b -is [System.Windows.Documents.Section]) {
            [void]$sb.Append('<div>'); Add-SigBlocks $sb $b.Blocks; [void]$sb.Append('</div>')
        } elseif ($b -is [System.Windows.Documents.BlockUIContainer]) {
            if ($b.Child -is [System.Windows.Controls.Image]) { [void]$sb.Append('<p style="margin:0">' + (Get-SigImgHtml $b.Child $true) + '</p>') }
        }
    }
}
# Slike u dokumentu editora (u tekstu i kao zaseban blok)
function Get-SigDocImages($doc) {
    $list = New-Object System.Collections.ArrayList
    $p = $doc.ContentStart
    while ($null -ne $p -and $p.CompareTo($doc.ContentEnd) -lt 0) {
        $el = $p.GetAdjacentElement([System.Windows.Documents.LogicalDirection]::Forward)
        if (($el -is [System.Windows.Documents.InlineUIContainer] -or $el -is [System.Windows.Documents.BlockUIContainer]) -and $el.Child -is [System.Windows.Controls.Image]) { [void]$list.Add($el.Child) }
        $p = $p.GetNextContextPosition([System.Windows.Documents.LogicalDirection]::Forward)
    }
    return , $list
}
function Test-SigDocEmpty($rtb) {
    $t = ([System.Windows.Documents.TextRange]::new($rtb.Document.ContentStart, $rtb.Document.ContentEnd)).Text
    return (-not $t.Trim() -and (Get-SigDocImages $rtb.Document).Count -eq 0)
}
# Mejl iz dokumenta; slike se skupljaju iznova (samo one koje su u potpisu)
function ConvertTo-SigMailHtml($rtb) {
    $s = $state.Sig
    $s.Images.Clear()
    if (Test-SigDocEmpty $rtb) { return '' }
    $sb = New-Object System.Text.StringBuilder
    Add-SigBlocks $sb $rtb.Document.Blocks
    # prazni redovi na kraju se ne salju
    return [regex]::Replace($sb.ToString(), '(<p style="[^"]*"><span style="[^"]*">&nbsp;</span></p>)+$', '')
}
# Dokument editora za bazu (XamlPackage: tekst, formatiranje i slike) / iz baze
function Get-SigDocBytes($rtb) {
    $ms = [IO.MemoryStream]::new()
    ([System.Windows.Documents.TextRange]::new($rtb.Document.ContentStart, $rtb.Document.ContentEnd)).Save($ms, [System.Windows.DataFormats]::XamlPackage)
    return , $ms.ToArray()
}
function Set-SigDocBytes($rtb, [byte[]]$bytes) {
    $rtb.Document.Blocks.Clear()
    ([System.Windows.Documents.TextRange]::new($rtb.Document.ContentStart, $rtb.Document.ContentEnd)).Load([IO.MemoryStream]::new($bytes), [System.Windows.DataFormats]::XamlPackage)
}

# ---------- traka ----------
function Update-SigInfo {
    $s = $state.Sig
    $n = (Get-SigDocImages $s.SigRtb.Document).Count
    $s.SigImgInfo.Text = $(if ($n) { "Slike u potpisu: $n (šalju se u samom mejlu, pa ih vidi svaki primalac)." } else { 'Slike u potpisu: nema.' })
}
# Svojstvo teksta na oznaku (font, velicina, boja); fokus se vraca u editor
function Set-SigProp($dp, $value) {
    $s = $state.Sig
    try { $s.SigRtb.Selection.ApplyPropertyValue($dp, $value) } catch { Set-Msg $s.SigStatus ('Promjena nije primijenjena: ' + $_.Exception.Message) 'err' }
    [void]$s.SigRtb.Focus()
}
# Slike u oznaci ili odmah pored kursora
function Get-SigSelectedImages {
    $rtb = $state.Sig.SigRtb
    $sel = $rtb.Selection
    $list = New-Object System.Collections.ArrayList
    $p = $sel.Start
    while ($null -ne $p -and $p.CompareTo($sel.End) -lt 0) {
        $el = $p.GetAdjacentElement([System.Windows.Documents.LogicalDirection]::Forward)
        if (($el -is [System.Windows.Documents.InlineUIContainer] -or $el -is [System.Windows.Documents.BlockUIContainer]) -and $el.Child -is [System.Windows.Controls.Image]) { [void]$list.Add($el.Child) }
        $p = $p.GetNextContextPosition([System.Windows.Documents.LogicalDirection]::Forward)
    }
    if ($list.Count -eq 0) {
        foreach ($dir in @([System.Windows.Documents.LogicalDirection]::Backward, [System.Windows.Documents.LogicalDirection]::Forward)) {
            $el = $sel.Start.GetAdjacentElement($dir)
            if ($el -is [System.Windows.Documents.InlineUIContainer] -and $el.Child -is [System.Windows.Controls.Image]) { [void]$list.Add($el.Child); break }
        }
    }
    return , $list
}
function Set-SigImgWidth([int]$w) {
    $s = $state.Sig
    $imgs = Get-SigSelectedImages
    if ($imgs.Count -eq 0) { Set-Msg $s.SigStatus 'Označi sliku u potpisu (ili postavi kursor odmah pored nje), pa izaberi širinu.' 'err'; return }
    foreach ($img in $imgs) {
        $img.Stretch = [System.Windows.Media.Stretch]::Uniform
        $img.Height = [double]::NaN
        if ($w -gt 0) { $img.Width = $w } else { $img.Width = $img.Source.Width }
    }
    $s.Dirty = $true
    [void]$s.SigRtb.Focus()
}
function Add-SigImageFile {
    $s = $state.Sig
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Slika (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp'
    if (-not $ofd.ShowDialog($s.Win)) { return }
    try {
        $bi = [System.Windows.Media.Imaging.BitmapImage]::new()
        $bi.BeginInit()
        $bi.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bi.StreamSource = [IO.MemoryStream]::new([IO.File]::ReadAllBytes($ofd.FileName))
        $bi.EndInit(); $bi.Freeze()
        $img = [System.Windows.Controls.Image]::new()
        $img.Source = $bi
        $img.Stretch = [System.Windows.Media.Stretch]::Uniform
        $img.Width = $(if ($bi.Width -gt 300) { 250 } else { $bi.Width })
        $pos = $s.SigRtb.CaretPosition.GetInsertionPosition([System.Windows.Documents.LogicalDirection]::Forward)
        [void][System.Windows.Documents.InlineUIContainer]::new($img, $pos)
        $s.Dirty = $true
        Update-SigInfo
        Set-Msg $s.SigStatus "Dodata slika $([IO.Path]::GetFileName($ofd.FileName)). Širina se mijenja: označi sliku pa Širina slike." 'muted'
    } catch { Set-Msg $s.SigStatus ('Slika se ne može dodati: ' + $_.Exception.Message) 'err' }
    [void]$s.SigRtb.Focus()
}

# =====================================================================
#  3.63.0: LOGO NA KARTICAMA ANALITIKE I BANERI (PROMOCIJE) U POTPISU
# =====================================================================
# U _Izvjestaji_PotpisSlike (bez promjene tabele; sve se upisuje na Sacuvaj, zajedno sa potpisom):
#   cerit-logo@cerovo        image/png                   logo u cosku kartica pokazatelja (Posalji-Izvjestaje.ps1 1.30.0; i bez potpisa)
#   __baneri__               application/json            podesavanja banera: prikaz, sekunde, prelaz, sirina, nazivi, linkovi, redoslijed
#   __baner_izvor_N__        application/x-cerit-baner   izvorna slika banera (za ponovno uredjivanje; server je ne ucitava)
#   cerit-baneri.*@cerovo    image/gif                   slajder: jedna animirana slika (pravi je Cer IT, resursi\CerGif.cs)
#   cerit-banerN.*@cerovo    image/jpeg                  jedan ispod drugog: svaki baner svoja slika
# Baneri su HTML na kraju potpisa (acPotpisHtml) - salju se kad je potpis ukljucen, kao i ostale slike potpisa (cid).
$SigLogoCid     = 'cerit-logo@cerovo'                  # isti cid kao u Posalji-Izvjestaje.ps1 ($BrandLogoCid)
$SigBanCfgCid   = '__baneri__'
$SigBanCfgType  = 'application/json'
$SigBanSrcType  = 'application/x-cerit-baner'
$SigBanMax      = 6
$SigBanXaml     = Get-CerText 'xaml\baneri.xaml'
$CerGifCs       = Get-CerText 'resursi\CerGif.cs'
function New-SigBanState { return @{ Mode = 'SLAJDER'; Sec = 4; Fade = $false; W = 600; Items = (New-Object System.Collections.ArrayList) } }
function Copy-SigBanState($b) {
    $c = @{ Mode = [string]$b.Mode; Sec = [int]$b.Sec; Fade = [bool]$b.Fade; W = [int]$b.W; Items = (New-Object System.Collections.ArrayList) }
    foreach ($it in $b.Items) { [void]$c.Items.Add(@{ Name = [string]$it.Name; Link = [string]$it.Link; On = [bool]$it.On; Bytes = $it.Bytes; Thumb = $it.Thumb }) }
    return $c
}
# bajtovi slike -> zamrznut BitmapSource ($null ako slika ne valja); animirani GIF = prvi kadar
function ConvertTo-SigBitmap($b) {
    if (-not ($b -is [byte[]]) -or $b.Length -lt 8) { return $null }
    try {
        $bi = [System.Windows.Media.Imaging.BitmapImage]::new()
        $bi.BeginInit()
        $bi.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bi.StreamSource = [IO.MemoryStream]::new([byte[]]$b)
        $bi.EndInit(); $bi.Freeze()
        if ($bi.PixelWidth -lt 1 -or $bi.PixelHeight -lt 1) { return $null }
        return $bi
    } catch { return $null }
}
# Slika "contain" na bijeloj podlozi w x h (centrirano) -> @{ Bmp; Px (BGRA, red po red) }
function New-SigBanFrame($src, [int]$w, [int]$h) {
    $dv = [System.Windows.Media.DrawingVisual]::new()
    [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($dv, [System.Windows.Media.BitmapScalingMode]::HighQuality)
    $dc = $dv.RenderOpen()
    try {
        $dc.DrawRectangle([System.Windows.Media.Brushes]::White, $null, [System.Windows.Rect]::new(0, 0, $w, $h))
        $sc = [Math]::Min($w / [double]$src.PixelWidth, $h / [double]$src.PixelHeight)
        $dw = $src.PixelWidth * $sc; $dh = $src.PixelHeight * $sc
        $dc.DrawImage($src, [System.Windows.Rect]::new(($w - $dw) / 2, ($h - $dh) / 2, $dw, $dh))
    } finally { $dc.Close() }
    $rt = [System.Windows.Media.Imaging.RenderTargetBitmap]::new($w, $h, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $rt.Render($dv); $rt.Freeze()
    $px = New-Object byte[] ($w * $h * 4)
    $rt.CopyPixels($px, $w * 4, 0)
    return @{ Bmp = $rt; Px = $px }
}
function ConvertTo-SigJpeg($bmp, [int]$q = 88) {
    $e = [System.Windows.Media.Imaging.JpegBitmapEncoder]::new(); $e.QualityLevel = $q
    $e.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($bmp))
    $ms = [IO.MemoryStream]::new(); $e.Save($ms)
    return , $ms.ToArray()
}
# visina banera za sirinu $w (proporcije prve slike), 40 - 800 px
function Get-SigBanHeight($src, [int]$w) { return [int][Math]::Max(40, [Math]::Min(800, [Math]::Round($w * [double]$src.PixelHeight / [double]$src.PixelWidth))) }
# Link banera: https://, http:// ili mailto: kakav jeste; adresa bez https:// (www.primjer.com/akcija) dobije https://; inace ''
function Get-SigBanLink([string]$t) {
    $t = ([string]$t).Trim()
    if (-not $t) { return '' }
    if ($t -match '^(?i)(https?://[^\s"<>]+|mailto:[^\s"<>]+)$') { return $t }
    if ($t -match '^(?i)[a-z0-9][a-z0-9\-\.]*\.[a-z]{2,}(:\d+)?(/[^\s"<>]*)?$') { return 'https://' + $t }
    return ''
}
function Initialize-CerGif { if (-not ('CerGif' -as [type])) { Add-CerType 'CerGif' $CerGifCs } }
# HTML banera za kraj potpisa i slike za mejl. Vraca $null (nema ukljucenih banera) ili @{ Html; Rows (@{ Cid; Type; Bytes }); Bytes; Kind; W; H }.
function Build-SigBanners($ban) {
    if ($null -eq $ban) { return $null }
    $on = @($ban.Items | Where-Object { $_.On -and $_.Bytes -is [byte[]] })
    if ($on.Count -eq 0) { return $null }
    $w = [int][Math]::Max(200, [Math]::Min(1200, [int]$ban.W))
    $tag = [Guid]::NewGuid().ToString('N').Substring(0, 8)
    $srcs = New-Object System.Collections.ArrayList
    foreach ($it in $on) {
        $bm = ConvertTo-SigBitmap ([byte[]]$it.Bytes)
        if ($null -eq $bm) { throw "slika banera '$($it.Name)' se ne može otvoriti." }
        [void]$srcs.Add($bm)
    }
    $f = "font-family:'Segoe UI',Arial,sans-serif"
    $enc = { param([string]$x) [System.Net.WebUtility]::HtmlEncode($x) }
    $rows = New-Object System.Collections.ArrayList
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<table role="presentation" cellpadding="0" cellspacing="0" border="0" style="margin-top:14px;border-collapse:collapse">')
    $img = { param([string]$cid, [int]$iw, [int]$ih, [string]$alt, [string]$link)
        $t = '<img src="cid:' + $cid + '" width="' + $iw + '" height="' + $ih + '" alt="' + (& $enc $alt) + '" style="display:block;border:0;outline:none;width:' + $iw + 'px;max-width:100%;height:auto;border-radius:10px">'
        if ($link) { $t = '<a href="' + (& $enc $link) + '" target="_blank" style="text-decoration:none">' + $t + '</a>' }
        return $t }
    $res = @{ Html = ''; Rows = $rows; Bytes = 0; Kind = ''; W = $w; H = 0 }
    if ($ban.Mode -eq 'SLAJDER' -and $on.Count -gt 1) {
        # slajder: jedna animirana slika (svi kadrovi iste velicine - proporcije prvog banera)
        $h = Get-SigBanHeight $srcs[0] $w
        Initialize-CerGif
        $px = @(foreach ($sr in $srcs) { , (New-SigBanFrame $sr $w $h).Px })
        $fr = New-Object 'System.Collections.Generic.List[byte[]]'
        $del = New-Object 'System.Collections.Generic.List[int]'
        for ($i = 0; $i -lt $px.Count; $i++) {
            $fr.Add([byte[]]$px[$i]); $del.Add([int]$ban.Sec * 100)
            if ($ban.Fade) {
                $nx = [byte[]]$px[($i + 1) % $px.Count]
                foreach ($t in @(0.33, 0.67)) { $fr.Add([CerGif]::Blend([byte[]]$px[$i], $nx, $t)); $del.Add(8) }
            }
        }
        $gif = [CerGif]::Encode($w, $h, $fr, $del)
        $cid = "cerit-baneri.$tag@cerovo"
        [void]$rows.Add(@{ Cid = $cid; Type = 'image/gif'; Bytes = $gif })
        $links = @($on | Where-Object { Get-SigBanLink $_.Link })
        $main = $(if ($links.Count) { Get-SigBanLink $links[0].Link } else { '' })
        $alt = (@($on | ForEach-Object { ([string]$_.Name).Trim() } | Where-Object { $_ }) -join ' · ')
        # 3.67.0: bez reda sa linkovima ispod slajdera - klik na slajder vodi na link prvog banera koji ga ima
        [void]$sb.Append('<tr><td>' + (& $img $cid $w $h $alt $main) + '</td></tr>')
        $res.Kind = 'GIF'; $res.H = $h
    } else {
        # jedan ispod drugog: svaki baner svoja slika i svoj link (proporcije svake slike)
        for ($i = 0; $i -lt $on.Count; $i++) {
            $h = Get-SigBanHeight $srcs[$i] $w
            $fx = New-SigBanFrame $srcs[$i] $w $h
            $jb = ConvertTo-SigJpeg $fx.Bmp 88
            $cid = "cerit-baner$($i + 1).$tag@cerovo"
            [void]$rows.Add(@{ Cid = $cid; Type = 'image/jpeg'; Bytes = $jb })
            $pt = $(if ($i -gt 0) { 'padding-top:10px' } else { '' })
            [void]$sb.Append('<tr><td style="' + $pt + '">' + (& $img $cid $w $h ([string]$on[$i].Name) (Get-SigBanLink $on[$i].Link)) + '</td></tr>')
            if ($i -eq 0) { $res.H = $h }
        }
        $res.Kind = 'JPG'
    }
    [void]$sb.Append('</table>')
    $res.Html = $sb.ToString()
    foreach ($r in $rows) { $res.Bytes += ([byte[]]$r.Bytes).Length }
    return $res
}
# Logo: najvise 256 x 96 px (proporcije se cuvaju), PNG sa providnom pozadinom
function New-SigLogoBytes($src) {
    $sc = [Math]::Min(1.0, [Math]::Min(256 / [double]$src.PixelWidth, 96 / [double]$src.PixelHeight))
    $w = [Math]::Max(1, [int][Math]::Round($src.PixelWidth * $sc)); $h = [Math]::Max(1, [int][Math]::Round($src.PixelHeight * $sc))
    $dv = [System.Windows.Media.DrawingVisual]::new()
    [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($dv, [System.Windows.Media.BitmapScalingMode]::HighQuality)
    $dc = $dv.RenderOpen()
    try { $dc.DrawImage($src, [System.Windows.Rect]::new(0, 0, $w, $h)) } finally { $dc.Close() }
    $rt = [System.Windows.Media.Imaging.RenderTargetBitmap]::new($w, $h, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $rt.Render($dv); $rt.Freeze()
    $e = [System.Windows.Media.Imaging.PngBitmapEncoder]::new()
    $e.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create($rt))
    $ms = [IO.MemoryStream]::new(); $e.Save($ms)
    return , $ms.ToArray()
}
function Add-SigLogoFile {
    $s = $state.Sig
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Slika (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp'
    $ofd.Title = 'Logo za kartice analitike (najbolje PNG sa providnom pozadinom)'
    if (-not $ofd.ShowDialog($s.Win)) { return }
    $src = ConvertTo-SigBitmap ([IO.File]::ReadAllBytes($ofd.FileName))
    if ($null -eq $src) { Set-Msg $s.SigStatus 'Logo se ne može otvoriti - izaberi PNG ili JPG sliku.' 'err'; return }
    try { $b = New-SigLogoBytes $src } catch { Set-Msg $s.SigStatus ('Logo se ne može pripremiti: ' + $_.Exception.Message) 'err'; return }
    $s.Logo = @{ Bytes = $b; Type = 'image/png'; Bmp = (ConvertTo-SigBitmap $b) }
    $s.Dirty = $true
    Update-SigBrandUi
    Set-Msg $s.SigStatus "Logo je izabran ($([IO.Path]::GetFileName($ofd.FileName))) - klikni Sačuvaj. U mejlovima je u uglu kartica analitike." 'muted'
}
# Kartica Logo / Baneri u prozoru potpisa
function Update-SigBrandUi {
    $s = $state.Sig
    if ($null -eq $s -or $null -eq $s.SigLogoInfo) { return }
    $lg = $s.Logo
    if ($null -ne $lg -and $null -eq $lg.Bmp) { $lg.Bmp = ConvertTo-SigBitmap ([byte[]]$lg.Bytes) }
    $s.SigLogoImg.Source = $(if ($null -ne $lg) { $lg.Bmp } else { $null })
    Show-Visible $s.SigLogoNone ($null -eq $lg)
    $s.SigLogoDel.IsEnabled = ($null -ne $lg -and -not $s.NoSetup)
    $s.SigLogoPick.IsEnabled = (-not $s.NoSetup)
    $s.SigLogoInfo.Text = $(if ($null -ne $lg -and $null -ne $lg.Bmp) { "U uglu kartica pokazatelja u mejlovima (i kad je potpis isključen); $($lg.Bmp.PixelWidth) × $($lg.Bmp.PixelHeight) px. Potrebna je skripta na serveru 1.30.0." }
                             else { 'Nije izabran: u uglu kartica je diskretan natpis CEROVO. Najbolje je PNG sa providnom pozadinom (znak ili natpis).' })
    $on = @($s.Ban.Items | Where-Object { $_.On })
    $first = @($on | Where-Object { $null -ne $_.Thumb -or $_.Bytes -is [byte[]] } | Select-Object -First 1)
    if ($first.Count -and $null -eq $first[0].Thumb) { $first[0].Thumb = ConvertTo-SigBitmap ([byte[]]$first[0].Bytes) }
    $s.SigBanImg.Source = $(if ($first.Count) { $first[0].Thumb } else { $null })
    $s.SigBanEdit.IsEnabled = (-not $s.NoSetup)
    $n = @($s.Ban.Items).Count
    if ($n -eq 0) { $s.SigBanInfo.Text = 'Nema banera. Dodaj promocije (slika + link) - prikazuju se na kraju potpisa svakog mejla.' }
    else {
        $how = $(if ($s.Ban.Mode -eq 'SLAJDER' -and $on.Count -gt 1) { "slajder, $($s.Ban.Sec) s po baneru$(if ($s.Ban.Fade) { ', blagi prelaz' })" } else { 'jedan ispod drugog' })
        $s.SigBanInfo.Text = "Uključeno $($on.Count) od $n · $how · širina $($s.Ban.W) px. Šalju se uz potpis (Dodaj potpis na sve mejlove)."
    }
}

# ---------- prozor Baneri u potpisu ----------
function Show-SigBanDialog {
    $s = $state.Sig
    if ($null -eq $s) { return }
    $w = New-WpfWindow $SigBanXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $s.Win)
    $b = @{ Win = $w; Work = (Copy-SigBanState $s.Ban); Ok = $false; Timer = $null; Deb = $null; Frames = @(); FrameIdx = 0; Loading = $true }
    foreach ($n in @('BanList', 'BanCount', 'BanAdd', 'BanModeSlide', 'BanModeList', 'BanSecPanel', 'BanSec', 'BanW', 'BanFade', 'BanHint', 'BanPrev', 'BanPrevLinks', 'BanPrevInfo', 'BanStatus', 'BanOk')) { $b[$n] = $w.FindName($n) }
    $state.SigBan = $b
    foreach ($x in @(2, 3, 4, 5, 6, 8, 10)) { [void]$b.BanSec.Items.Add("$x s") }
    foreach ($x in @(480, 560, 600, 640)) { [void]$b.BanW.Items.Add("$x px") }
    $b.BanSec.SelectedIndex = [Math]::Max(0, [array]::IndexOf([int[]]@(2, 3, 4, 5, 6, 8, 10), [int]$b.Work.Sec))
    $wi = [array]::IndexOf([int[]]@(480, 560, 600, 640), [int]$b.Work.W)
    if ($wi -lt 0) { $wi = 2; $b.Work.W = 600 }
    $b.BanW.SelectedIndex = $wi
    if ($b.Work.Mode -eq 'LISTA') { $b.BanModeList.IsChecked = $true } else { $b.BanModeSlide.IsChecked = $true }
    $b.BanFade.IsChecked = [bool]$b.Work.Fade
    $b.Loading = $false
    foreach ($rb in @($b.BanModeSlide, $b.BanModeList)) { $rb.Add_Checked({ $d = $state.SigBan; if ($null -ne $d -and -not $d.Loading) { $d.Work.Mode = $(if ($d.BanModeList.IsChecked -eq $true) { 'LISTA' } else { 'SLAJDER' }); Update-SigBanState } }) }
    $b.BanSec.Add_SelectionChanged({ $d = $state.SigBan; if ($null -ne $d -and -not $d.Loading) { $d.Work.Sec = @(2, 3, 4, 5, 6, 8, 10)[[Math]::Max(0, $d.BanSec.SelectedIndex)]; Update-SigBanState } })
    $b.BanW.Add_SelectionChanged({ $d = $state.SigBan; if ($null -ne $d -and -not $d.Loading) { $d.Work.W = @(480, 560, 600, 640)[[Math]::Max(0, $d.BanW.SelectedIndex)]; Update-SigBanState } })
    $b.BanFade.Add_Checked({ $d = $state.SigBan; if ($null -ne $d -and -not $d.Loading) { $d.Work.Fade = $true; Update-SigBanState } })
    $b.BanFade.Add_Unchecked({ $d = $state.SigBan; if ($null -ne $d -and -not $d.Loading) { $d.Work.Fade = $false; Update-SigBanState } })
    $b.BanAdd.Add_Click({ Add-SigBanFiles })
    $b.BanOk.Add_Click({
        $d = $state.SigBan
        foreach ($it in $d.Work.Items) {
            if (([string]$it.Link).Trim() -and -not (Get-SigBanLink $it.Link)) { Set-Msg $d.BanStatus "Link banera '$($it.Name)' nije ispravan - upiši punu adresu (počinje sa https://)." 'err' -NoToast; return }
        }
        $d.Ok = $true; $d.Win.Close()
    })
    $w.Add_Closing({ $d = $state.SigBan; if ($null -ne $d) { foreach ($t in @($d.Timer, $d.Deb)) { if ($null -ne $t) { $t.Stop() } } } })
    Show-SigBanRows
    Update-SigBanState
    try { [void]$w.ShowDialog() } finally { $state.SigBan = $null }
    if ($b.Ok) {
        foreach ($it in $b.Work.Items) { $it.Link = $(if (([string]$it.Link).Trim()) { Get-SigBanLink $it.Link } else { '' }); $it.Name = ([string]$it.Name).Trim() }
        $s.Ban = $b.Work
        $s.Dirty = $true
        Update-SigBrandUi
        Set-Msg $s.SigStatus 'Baneri su izmijenjeni - klikni Sačuvaj (ili Sačuvaj i pošalji probni mejl).' 'muted'
    }
}
function Add-SigBanFiles {
    $d = $state.SigBan
    $free = $SigBanMax - $d.Work.Items.Count
    if ($free -le 0) { Set-Msg $d.BanStatus "Najviše $SigBanMax banera." 'err' -NoToast; return }
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Slika (*.png;*.jpg;*.jpeg;*.gif;*.bmp)|*.png;*.jpg;*.jpeg;*.gif;*.bmp'
    $ofd.Multiselect = $true
    $ofd.Title = 'Baneri (promocije) - najbolje iste veličine, npr. 1200 × 400 px'
    if (-not $ofd.ShowDialog($d.Win)) { return }
    $bad = New-Object System.Collections.ArrayList
    $n = 0
    foreach ($fn in @($ofd.FileNames | Select-Object -First $free)) {
        $src = ConvertTo-SigBitmap ([IO.File]::ReadAllBytes($fn))
        if ($null -eq $src) { [void]$bad.Add([IO.Path]::GetFileName($fn)); continue }
        try {
            # izvor se cuva najvise 1600 px sirine (JPEG) - mejl dobija manju sliku po izabranoj sirini
            $ww = [Math]::Min(1600, $src.PixelWidth); $hh = [int][Math]::Max(1, [Math]::Round($ww * [double]$src.PixelHeight / [double]$src.PixelWidth))
            $fx = New-SigBanFrame $src $ww $hh
            $jb = ConvertTo-SigJpeg $fx.Bmp 92
        } catch { [void]$bad.Add([IO.Path]::GetFileName($fn)); continue }
        [void]$d.Work.Items.Add(@{ Name = [IO.Path]::GetFileNameWithoutExtension($fn); Link = ''; On = $true; Bytes = $jb; Thumb = (ConvertTo-SigBitmap $jb) })
        $n++
    }
    Show-SigBanRows
    Update-SigBanState
    $msg = "Dodato banera: $n. Upiši naziv i link za svaki."
    if (@($ofd.FileNames).Count -gt $free) { $msg += " Najviše $SigBanMax banera - višak nije dodat." }
    if ($bad.Count) { Set-Msg $d.BanStatus ($msg + ' Ne mogu se otvoriti: ' + ($bad -join ', ') + '.') 'err' -NoToast } else { Set-Msg $d.BanStatus $msg 'muted' -NoToast }
}
# Spisak banera: sličica, naziv, link, ukljucen, gore / dole / ukloni
function Show-SigBanRows {
    $d = $state.SigBan
    $d.BanList.Children.Clear()
    $win = $d.Win
    $items = $d.Work.Items
    $d.BanCount.Text = $(if ($items.Count) { "Baneri ($($items.Count) od najviše $SigBanMax)" } else { 'Baneri' })
    if ($items.Count -eq 0) {
        $t = New-Object System.Windows.Controls.TextBlock
        $t.Text = 'Još nema banera. Klikni Dodaj baner... i izaberi jednu ili više slika (promocije). Najbolje su slike iste veličine, npr. 1200 × 400 px.'
        $t.TextWrapping = 'Wrap'; $t.FontSize = 12; $t.Margin = New-Object System.Windows.Thickness(2, 8, 2, 0)
        $t.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$d.BanList.Children.Add($t)
        return
    }
    $mkBtn = { param([int]$glyph, [string]$tip, $item, [scriptblock]$click)
        $bt = New-Object System.Windows.Controls.Button
        $bt.Width = 30; $bt.Height = 30; $bt.MinHeight = 30; $bt.Padding = New-Object System.Windows.Thickness(0); $bt.Margin = New-Object System.Windows.Thickness(4, 0, 0, 0)
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.FontFamily = $win.FindResource('IconFont'); $tb.Text = [string][char]$glyph; $tb.FontSize = 12; $tb.HorizontalAlignment = 'Center'; $tb.VerticalAlignment = 'Center'
        $bt.Content = $tb; $bt.ToolTip = $tip; $bt.Tag = $item
        $bt.Add_Click($click)
        return $bt }
    for ($i = 0; $i -lt $items.Count; $i++) {
        $it = $items[$i]
        if ($null -eq $it.Thumb) { $it.Thumb = ConvertTo-SigBitmap ([byte[]]$it.Bytes) }
        $card = New-Object System.Windows.Controls.Border
        $card.CornerRadius = New-Object System.Windows.CornerRadius(8); $card.Padding = New-Object System.Windows.Thickness(10)
        $card.Margin = New-Object System.Windows.Thickness(0, 0, 0, 8); $card.BorderThickness = New-Object System.Windows.Thickness(1)
        $card.SetResourceReference([System.Windows.Controls.Border]::BackgroundProperty, 'CardBrush')
        $card.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
        if (-not $it.On) { $card.Opacity = 0.6 }
        $g = New-Object System.Windows.Controls.Grid
        foreach ($cw in @('Auto', '12', '*', 'Auto')) {
            $cd = New-Object System.Windows.Controls.ColumnDefinition
            if ($cw -eq 'Auto') { $cd.Width = [System.Windows.GridLength]::Auto } elseif ($cw -eq '*') { $cd.Width = New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) } else { $cd.Width = New-Object System.Windows.GridLength([double]$cw) }
            [void]$g.ColumnDefinitions.Add($cd)
        }
        # slicica
        $tf = New-Object System.Windows.Controls.Border
        $tf.Width = 168; $tf.Height = 64; $tf.CornerRadius = New-Object System.Windows.CornerRadius(6); $tf.ClipToBounds = $true; $tf.Background = [System.Windows.Media.Brushes]::White
        $tf.BorderThickness = New-Object System.Windows.Thickness(1); $tf.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush'); $tf.VerticalAlignment = 'Top'
        $im = New-Object System.Windows.Controls.Image
        $im.Source = $it.Thumb; $im.Stretch = 'Uniform'
        [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($im, [System.Windows.Media.BitmapScalingMode]::HighQuality)
        $tf.Child = $im
        [void]$g.Children.Add($tf)
        # naziv i link
        $sp = New-Object System.Windows.Controls.StackPanel
        [System.Windows.Controls.Grid]::SetColumn($sp, 2)
        foreach ($fld in @(@('Name', 'Naziv (opis slike - vidi se kad se slika ne prikaže)', 120), @('Link', 'Link (adresa na koju vodi klik, npr. https://...)', 500))) {
            $lb = New-Object System.Windows.Controls.TextBlock
            $lb.Text = $fld[1]; $lb.FontSize = 11; $lb.Margin = New-Object System.Windows.Thickness(0, $(if ($fld[0] -eq 'Name') { 0 } else { 6 }), 0, 3)
            $lb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
            $tx = New-Object System.Windows.Controls.TextBox
            $tx.Height = 30; $tx.MaxLength = [int]$fld[2]; $tx.Text = [string]$it[$fld[0]]
            $tx.Tag = @{ Item = $it; Key = $fld[0] }
            $tx.Add_TextChanged({ param($sn, $e) $sn.Tag.Item[$sn.Tag.Key] = $sn.Text; Update-SigBanState -Soft })
            [void]$sp.Children.Add($lb); [void]$sp.Children.Add($tx)
        }
        [void]$g.Children.Add($sp)
        # ukljucen, redoslijed, ukloni
        $rp = New-Object System.Windows.Controls.StackPanel
        $rp.Margin = New-Object System.Windows.Thickness(12, 0, 0, 0)
        [System.Windows.Controls.Grid]::SetColumn($rp, 3)
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = 'Uključen'; $cb.IsChecked = [bool]$it.On; $cb.Tag = $it; $cb.Margin = New-Object System.Windows.Thickness(0, 2, 0, 10)
        $cb.Add_Click({ param($sn, $e) $sn.Tag.On = ($sn.IsChecked -eq $true); Show-SigBanRows; Update-SigBanState })
        [void]$rp.Children.Add($cb)
        $bp = New-Object System.Windows.Controls.StackPanel
        $bp.Orientation = 'Horizontal'
        $up = & $mkBtn 0xE74A 'Pomjeri gore' $it { param($sn, $e) Move-SigBanItem $sn.Tag -1 }
        $dn = & $mkBtn 0xE74B 'Pomjeri dole' $it { param($sn, $e) Move-SigBanItem $sn.Tag 1 }
        $rm = & $mkBtn 0xE74D 'Ukloni baner' $it { param($sn, $e) $dd = $state.SigBan; [void]$dd.Work.Items.Remove($sn.Tag); Show-SigBanRows; Update-SigBanState }
        $up.Margin = New-Object System.Windows.Thickness(0); $up.IsEnabled = ($i -gt 0); $dn.IsEnabled = ($i -lt $items.Count - 1)
        foreach ($x in @($up, $dn, $rm)) { [void]$bp.Children.Add($x) }
        [void]$rp.Children.Add($bp)
        [void]$g.Children.Add($rp)
        $card.Child = $g
        [void]$d.BanList.Children.Add($card)
    }
}
function Move-SigBanItem($item, [int]$dir) {
    $d = $state.SigBan
    $i = $d.Work.Items.IndexOf($item)
    $j = $i + $dir
    if ($i -lt 0 -or $j -lt 0 -or $j -ge $d.Work.Items.Count) { return }
    $d.Work.Items.RemoveAt($i); $d.Work.Items.Insert($j, $item)
    Show-SigBanRows
    Update-SigBanState
}
# Stanje prozora (napomene) i pregled; -Soft (kucanje naziva / linka): pregled se osvjezi tek kad kucanje stane
function Update-SigBanState([switch]$Soft) {
    $d = $state.SigBan
    if ($null -eq $d) { return }
    $on = @($d.Work.Items | Where-Object { $_.On })
    $slide = ($d.Work.Mode -eq 'SLAJDER')
    Show-Visible $d.BanSecPanel $slide
    $d.BanFade.IsEnabled = $slide
    $d.BanHint.Text = $(if ($slide) { 'Slajder je jedna animirana slika (GIF): klik vodi na link prvog banera sa linkom, a ispod slajdera su linkovi svih banera - mejl programi ne dozvoljavaju poseban link za svaki kadar. Outlook 2016 i stariji prikazuju samo prvi baner (linkovi ispod rade svuda).' }
                         else { 'Svaki baner je posebna slika sa svojim linkom, jedan ispod drugog - radi u svim mejl programima.' })
    if ($null -eq $d.Deb) {
        $d.Deb = New-Object System.Windows.Threading.DispatcherTimer
        $d.Deb.Interval = [TimeSpan]::FromMilliseconds(450)
        $d.Deb.Add_Tick({ $x = $state.SigBan; if ($null -ne $x) { $x.Deb.Stop(); Update-SigBanPreview } })
    }
    $d.Deb.Stop()
    if ($Soft) { $d.Deb.Start() } else { Update-SigBanPreview }
}
# Pregled: slajder se smjenjuje (svakih N s), jedan ispod drugog = sve slike jedna ispod druge; velicina u mejlu (isti postupak kao Sacuvaj)
function Update-SigBanPreview {
    $d = $state.SigBan
    if ($null -eq $d) { return }
    if ($null -ne $d.Timer) { $d.Timer.Stop() }
    $on = @($d.Work.Items | Where-Object { $_.On -and $_.Bytes -is [byte[]] })
    if ($on.Count -eq 0) { $d.BanPrev.Source = $null; $d.BanPrevLinks.Text = ''; $d.BanPrevInfo.Text = 'Nema uključenih banera - u potpisu neće biti banera.'; return }
    try {
        $bn = Build-SigBanners $d.Work
        $w = [int]$bn.W
        if ($bn.Kind -eq 'GIF') {
            $d.Frames = @(foreach ($it in $on) { (New-SigBanFrame (ConvertTo-SigBitmap ([byte[]]$it.Bytes)) $w $bn.H).Bmp })
            $d.FrameIdx = 0
            $d.BanPrev.Source = $d.Frames[0]
            if ($null -eq $d.Timer) {
                $d.Timer = New-Object System.Windows.Threading.DispatcherTimer
                $d.Timer.Add_Tick({ $x = $state.SigBan; if ($null -ne $x -and $x.Frames.Count) { $x.FrameIdx = ($x.FrameIdx + 1) % $x.Frames.Count; $x.BanPrev.Source = $x.Frames[$x.FrameIdx] } })
            }
            $d.Timer.Interval = [TimeSpan]::FromSeconds([Math]::Max(1, [int]$d.Work.Sec))
            $d.Timer.Start()
            $first = @($on | ForEach-Object { Get-SigBanLink $_.Link } | Where-Object { $_ } | Select-Object -First 1)
            $d.BanPrevLinks.Text = $(if ($first.Count) { 'Klik na slajder vodi na: ' + $first[0] + '  (linkovi se ispod banera ne prikazuju)' } else { 'Nijedan baner nema link - slajder nije klikabilan.' })
            $kind = "slajder (GIF) $w × $($bn.H) px, $($on.Count) banera"
        } else {
            # sve slike jedna ispod druge u jednoj slici pregleda
            $bms = @(foreach ($it in $on) { $sr = ConvertTo-SigBitmap ([byte[]]$it.Bytes); (New-SigBanFrame $sr $w (Get-SigBanHeight $sr $w)).Bmp })
            $tot = 0; foreach ($x in $bms) { $tot += $x.PixelHeight }; $tot += 10 * ($bms.Count - 1)
            $dv = [System.Windows.Media.DrawingVisual]::new()
            $dc = $dv.RenderOpen()
            try { $y = 0; foreach ($x in $bms) { $dc.DrawImage($x, [System.Windows.Rect]::new(0, $y, $w, $x.PixelHeight)); $y += $x.PixelHeight + 10 } } finally { $dc.Close() }
            $rt = [System.Windows.Media.Imaging.RenderTargetBitmap]::new($w, $tot, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
            $rt.Render($dv); $rt.Freeze()
            $d.BanPrev.Source = $rt
            $d.BanPrevLinks.Text = ''
            $kind = "$($on.Count) slika širine $w px"
        }
        $d.BanPrevInfo.Text = "U mejlu: $kind, $([Math]::Max(1, [Math]::Round($bn.Bytes / 1KB))) KB (uz slike potpisa najviše $([Math]::Round($SigMaxBytes / 1KB)) KB uz svaki mejl)."
        if ($bn.Bytes -gt $SigMaxBytes) { Set-Msg $d.BanStatus 'Baneri su preveliki za svaki mejl - isključi blagi prelaz, smanji širinu ili broj banera.' 'err' -NoToast }
    } catch {
        $d.BanPrev.Source = $null
        $d.BanPrevInfo.Text = 'Pregled se ne može napraviti: ' + $_.Exception.Message
    }
}
# Baneri iz baze: podesavanja (JSON) + izvorne slike
function Import-SigBanners($rows) {
    $ban = New-SigBanState
    $cfg = $null; $src = @{}
    foreach ($r in $rows) {
        $cid = ([string]$r['acCid']).Trim(); $typ = ([string]$r['acTip']).Trim()
        $b = Get-ByteArray $r['acSlika']
        if ($null -eq $b) { continue }
        if ($cid -eq $SigBanCfgCid) { $cfg = [Text.Encoding]::UTF8.GetString($b) }
        elseif ($typ -eq $SigBanSrcType) { $src[$cid] = $b }
    }
    if (-not $cfg) { return $ban }
    try { $j = ConvertFrom-Json $cfg } catch { return $ban }
    if (@('SLAJDER', 'LISTA') -contains [string]$j.prikaz) { $ban.Mode = [string]$j.prikaz }
    if ([int]$j.sekundi -ge 2 -and [int]$j.sekundi -le 10) { $ban.Sec = [int]$j.sekundi }
    if ([int]$j.sirina -ge 200 -and [int]$j.sirina -le 1200) { $ban.W = [int]$j.sirina }
    $ban.Fade = [bool]$j.prelaz
    foreach ($x in @($j.baneri)) {
        $k = [string]$x.izvor
        if (-not $src.ContainsKey($k)) { continue }
        [void]$ban.Items.Add(@{ Name = [string]$x.naziv; Link = [string]$x.link; On = [bool]$x.ukljucen; Bytes = $src[$k]; Thumb = $null })
    }
    return $ban
}
# Redovi za bazu (podesavanja + izvorne slike); slike za mejl dodaje Build-SigBanners
function Get-SigBanDbRows($ban) {
    $rows = New-Object System.Collections.ArrayList
    if ($null -eq $ban -or $ban.Items.Count -eq 0) { return , $rows }
    $list = New-Object System.Collections.ArrayList
    for ($i = 0; $i -lt $ban.Items.Count; $i++) {
        $it = $ban.Items[$i]
        $k = "__baner_izvor_$($i + 1)__"
        [void]$rows.Add(@{ Cid = $k; Type = $SigBanSrcType; Bytes = [byte[]]$it.Bytes })
        [void]$list.Add([ordered]@{ naziv = [string]$it.Name; link = [string]$it.Link; ukljucen = [bool]$it.On; izvor = $k })
    }
    $cfg = [ordered]@{ verzija = 1; prikaz = [string]$ban.Mode; sekundi = [int]$ban.Sec; prelaz = [bool]$ban.Fade; sirina = [int]$ban.W; baneri = @($list) }
    [void]$rows.Insert(0, @{ Cid = $SigBanCfgCid; Type = $SigBanCfgType; Bytes = [Text.Encoding]::UTF8.GetBytes((ConvertTo-Json $cfg -Depth 4 -Compress)) })
    return , $rows
}

# ---------- baza ----------
function Import-SigFromDb {
    $s = $state.Sig
    try {
        Invoke-OSql $s.Conn "SET NOCOUNT ON; SELECT COL_LENGTH('dbo._Izvjestaji_Postavke', 'acPotpisHtml') AS Kol, COL_LENGTH('dbo._Izvjestaji_Postavke', 'acNapomena') AS Nap, CASE WHEN OBJECT_ID('dbo._Izvjestaji_PotpisSlike', 'U') IS NULL THEN 0 ELSE 1 END AS Tab;" @{} 'table' 30
        $c = $state.ORes.Tables[0].Rows[0]
        if ($c['Kol'] -is [System.DBNull] -or [int]$c['Tab'] -eq 0) {
            $s.NoSetup = $true
            Set-Msg $s.SigStatus 'U bazi još nema mjesta za potpis: pokreni SETUP - Izvjestaji komercijalistima.sql (dodaje kolone i tabelu za potpis), pa otvori ponovo.' 'err'
            $s.SigSave.IsEnabled = $false; $s.SigTest.IsEnabled = $false
            Update-SigBrandUi
            return
        }
        $s.NoteCols = -not ($c['Nap'] -is [System.DBNull])
        $noteSql = $(if ($s.NoteCols) { ", acNapomena AS Napomena, anNapomena AS NapUkljucena" } else { '' })
        Invoke-OSql $s.Conn ("SET NOCOUNT ON; SELECT TOP 1 LEN(ISNULL(acPotpisHtml, N'')) AS Duzina, anPotpis AS Ukljucen, ISNULL(acPosiljalac, '') AS Posiljalac$noteSql FROM dbo._Izvjestaji_Postavke ORDER BY anId; " +
                             "SELECT acSlika FROM dbo._Izvjestaji_PotpisSlike WHERE acCid = @d; " +
                             "SELECT acCid, acTip, acSlika FROM dbo._Izvjestaji_PotpisSlike WHERE acCid IN (@lg, @bc) OR acTip = @bt;") @{
            '@d' = (New-OVarchar $SigDocCid 100); '@lg' = (New-OVarchar $SigLogoCid 100); '@bc' = (New-OVarchar $SigBanCfgCid 100); '@bt' = (New-OVarchar $SigBanSrcType 50) } 'table' 60
        $ds = $state.ORes
    } catch { Set-Msg $s.SigStatus ('Potpis se ne može učitati: ' + $_.Exception.Message) 'err'; return }
    $len = 0; $from = ''
    $s.Loading = $true
    try {
        $s.SigNote.Text = $SigNoteDefault; $s.SigNoteOn.IsChecked = $true
        if ($ds.Tables[0].Rows.Count) {
            $r = $ds.Tables[0].Rows[0]
            $len = [int]$r['Duzina']
            $s.SigOn.IsChecked = [bool]$r['Ukljucen']
            $from = ([string]$r['Posiljalac']).Trim()
            if ($s.NoteCols) {
                if (-not ($r['Napomena'] -is [System.DBNull]) -and ([string]$r['Napomena']).Trim()) { $s.SigNote.Text = [string]$r['Napomena'] }
                $s.SigNoteOn.IsChecked = [bool]$r['NapUkljucena']
            }
        }
        $doc = $null
        if ($ds.Tables[1].Rows.Count) { $doc = Get-ByteArray $ds.Tables[1].Rows[0]['acSlika'] }
        # 3.63.0: logo na karticama i baneri
        $s.Logo = $null
        if ($ds.Tables.Count -gt 2) {
            foreach ($r in $ds.Tables[2].Rows) {
                if (([string]$r['acCid']).Trim() -eq $SigLogoCid) { $lb = Get-ByteArray $r['acSlika']; if ($null -ne $lb) { $s.Logo = @{ Bytes = $lb; Type = ([string]$r['acTip']).Trim(); Bmp = $null } } }
            }
            $s.Ban = Import-SigBanners $ds.Tables[2].Rows
        }
        if ($doc) { try { Set-SigDocBytes $s.SigRtb $doc } catch { Set-Msg $s.SigStatus ('Sačuvani potpis se ne može otvoriti: ' + $_.Exception.Message) 'err' } }
    } finally { $s.Loading = $false }
    $adr = $(if ($from) { $from } else { '(adresa pošiljaoca iz Podešavanja slanja)' })
    if ($s.NoteCols) {
        $s.SigNoteHint.Text = "{adresa} se u mejlu zamjenjuje adresom pošiljaoca ($adr). Riječ sa dvotačkom na početku (npr. Napomena:) i adresa su podebljani; novi red ostaje novi red."
    } else {
        $s.SigNote.IsReadOnly = $true; $s.SigNoteOn.IsEnabled = $false; $s.SigNoteReset.IsEnabled = $false
        $s.SigNoteHint.Text = "Server sada šalje ovu (podrazumijevanu) napomenu, sa adresom $adr. Za izmjenu napomene pokreni SETUP - Izvjestaji komercijalistima.sql (dodaje kolone acNapomena i anNapomena), pa otvori ponovo."
    }
    $s.Dirty = $false
    Update-SigInfo
    Update-SigBrandUi
    if ($doc) { Set-Msg $s.SigStatus "Učitan sačuvani potpis ($(if ($s.SigOn.IsChecked) { 'uključen' } else { 'isključen' }))." 'muted' }
    elseif ($len -gt 0) { Set-Msg $s.SigStatus 'Sačuvani potpis je napravljen u ranijem editoru i ovdje se ne može urediti. Zalijepi potpis iz Worda (Ctrl+V) i klikni Sačuvaj - zamijeniće stari.' 'muted' }
    else { Set-Msg $s.SigStatus 'Potpis još nije podešen. Zalijepi ga iz Worda (Ctrl+V) ili ga napiši.' 'muted' }
    [void]$s.SigRtb.Focus()
}
function Save-Sig([switch]$Quiet) {
    $s = $state.Sig
    if ($s.NoSetup) { return $false }
    $on = ($s.SigOn.IsChecked -eq $true)
    try { $html = ConvertTo-SigMailHtml $s.SigRtb } catch { Set-Msg $s.SigStatus ('Potpis se ne može pripremiti za mejl: ' + $_.Exception.Message) 'err'; return $false }
    # 3.63.0: baneri na kraju potpisa (slike za mejl se prave sada, iz izvornih slika)
    $bn = $null
    try { $bn = Build-SigBanners $s.Ban } catch { Set-Msg $s.SigStatus ('Baneri se ne mogu pripremiti: ' + $_.Exception.Message) 'err'; return $false }
    $docHtml = $html
    if ($null -ne $bn) { $html += $bn.Html }
    if ($on -and -not $html) { Set-Msg $s.SigStatus 'Potpis je prazan - zalijepi ga iz Worda ili isključi Dodaj potpis.' 'err'; return $false }
    $note = $s.SigNote.Text.Trim(); $noteOn = ($s.SigNoteOn.IsChecked -eq $true)
    if ($s.NoteCols -and $noteOn -and -not $note) { Set-Msg $s.SigStatus 'Napomena je prazna - upiši tekst, vrati podrazumijevanu ili isključi napomenu.' 'err'; return $false }
    $noteVal = $(if ($note -ceq $SigNoteDefault) { $null } else { $note })      # podrazumijevani tekst = NULL (prati buduce izmjene)
    $used = @($s.Images)
    $total = 0; foreach ($im in $used) { $total += $im.Bytes.Length }
    if ($null -ne $bn) { $total += $bn.Bytes }
    if ($total -gt $SigMaxBytes) { Set-Msg $s.SigStatus "Ništa nije upisano: slike u potpisu$(if ($null -ne $bn) { ' (sa banerima)' }) imaju $([Math]::Round($total / 1KB)) KB (najviše $([Math]::Round($SigMaxBytes / 1KB)) KB uz svaki mejl). Smanji slike$(if ($null -ne $bn) { ', isključi blagi prelaz ili smanji širinu banera' }) pa probaj ponovo." 'err'; return $false }
    $doc = $null
    if ($docHtml) { try { $doc = Get-SigDocBytes $s.SigRtb } catch { $doc = $null } }
    # ostali redovi (3.63.0): logo, podesavanja i izvorne slike banera, slike banera za mejl
    $more = New-Object System.Collections.ArrayList
    if ($null -ne $s.Logo -and $s.Logo.Bytes -is [byte[]]) { [void]$more.Add(@{ Cid = $SigLogoCid; Type = $(if ($s.Logo.Type) { [string]$s.Logo.Type } else { 'image/png' }); Bytes = [byte[]]$s.Logo.Bytes }) }
    foreach ($x in (Get-SigBanDbRows $s.Ban)) { [void]$more.Add($x) }
    if ($null -ne $bn) { foreach ($x in $bn.Rows) { [void]$more.Add($x) } }
    $noteSet = $(if ($s.NoteCols) { ', acNapomena = @n, anNapomena = @non' } else { '' })
    $sql = "SET NOCOUNT ON; UPDATE dbo._Izvjestaji_Postavke SET acPotpisHtml = @h, anPotpis = @on$noteSet, adTimeChg = GETDATE(), acUserChg = @usr; DELETE FROM dbo._Izvjestaji_PotpisSlike; "
    $prm = @{ '@h' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = -1; Value = $html }; '@on' = [int]$on; '@usr' = (New-OVarchar $LoginUser 128) }
    if ($s.NoteCols) { $prm['@n'] = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = -1; Value = $(if ($null -eq $noteVal) { [System.DBNull]::Value } else { $noteVal }) }; $prm['@non'] = [int]$noteOn }
    $i = 0
    foreach ($im in $used) {
        $sql += "INSERT INTO dbo._Izvjestaji_PotpisSlike (acCid, acTip, acSlika) VALUES (@c$i, @t$i, @b$i); "
        $prm["@c$i"] = (New-OVarchar $im.Cid 100); $prm["@t$i"] = (New-OVarchar $im.Type 50); $prm["@b$i"] = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = [byte[]]$im.Bytes }
        $i++
    }
    if ($doc) {
        $sql += 'INSERT INTO dbo._Izvjestaji_PotpisSlike (acCid, acTip, acSlika) VALUES (@dc, @dt, @db); '
        $prm['@dc'] = (New-OVarchar $SigDocCid 100); $prm['@dt'] = (New-OVarchar $SigDocType 50); $prm['@db'] = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = [byte[]]$doc }
    }
    $j = 0
    foreach ($x in $more) {
        $sql += "INSERT INTO dbo._Izvjestaji_PotpisSlike (acCid, acTip, acSlika) VALUES (@xc$j, @xt$j, @xb$j); "
        $prm["@xc$j"] = (New-OVarchar $x.Cid 100); $prm["@xt$j"] = (New-OVarchar $x.Type 50); $prm["@xb$j"] = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = [byte[]]$x.Bytes }
        $j++
    }
    $sql += "SELECT (SELECT COUNT(*) FROM dbo._Izvjestaji_PotpisSlike) AS Redova, (SELECT TOP 1 LEN(ISNULL(acPotpisHtml, N'')) FROM dbo._Izvjestaji_Postavke ORDER BY anId) AS Duzina" +
            $(if ($s.NoteCols) { ", (SELECT TOP 1 LEN(ISNULL(acNapomena, N'')) FROM dbo._Izvjestaji_Postavke ORDER BY anId) AS NapDuzina" } else { '' }) + ';'
    try {
        Invoke-OSql $s.Conn $sql $prm 'table' 120
        $v = $state.ORes.Tables[0].Rows[0]
    } catch { Set-Msg $s.SigStatus ('Potpis nije upisan: ' + $_.Exception.Message) 'err'; return $false }
    $want = $used.Count + $(if ($doc) { 1 } else { 0 }) + $more.Count
    if ([int]$v['Redova'] -ne $want -or [int]$v['Duzina'] -ne $html.Length) { Set-Msg $s.SigStatus "Potpis nije upisan kako treba (u bazi $($v['Redova']) od $want zapisa). Probaj ponovo." 'err'; return $false }
    if ($s.NoteCols -and [int]$v['NapDuzina'] -ne $(if ($null -eq $noteVal) { 0 } else { $noteVal.Length })) { Set-Msg $s.SigStatus 'Napomena nije upisana kako treba. Probaj ponovo.' 'err'; return $false }
    $banOn = @($s.Ban.Items | Where-Object { $_.On }).Count
    Write-AuditLog ("OPER    [$($s.Conn.Server) / $($s.Conn.Database)]  Izvjestaji: potpis u mejlovima $(if ($on) { 'UKLJUCEN' } else { 'iskljucen' }), slika $($used.Count) ($([Math]::Round($total / 1KB)) KB)" +
                    "; baneri $banOn / $($s.Ban.Items.Count)$(if ($null -ne $bn) { " ($($bn.Kind), $([Math]::Round($bn.Bytes / 1KB)) KB)" }); logo $(if ($null -ne $s.Logo) { 'DA' } else { 'ne' })" +
                    $(if ($s.NoteCols) { "; napomena $(if ($noteOn) { 'ukljucena' } else { 'iskljucena' })$(if ($null -eq $noteVal) { ' (podrazumijevana)' } else { " ($($noteVal.Length) znakova)" })" } else { '' }))
    $s.Dirty = $false
    if (-not $Quiet) { Set-Msg $s.SigStatus ("Sačuvano. Potpis $(if ($on) { 'se dodaje na sve mejlove' } else { 'je isključen' }) (slika: $($used.Count)$(if ($banOn) { ", baneri: $banOn" }), $([Math]::Round($total / 1KB)) KB)" + $(if ($s.NoteCols) { "; napomena je $(if ($noteOn) { 'uključena' } else { 'isključena' })." } else { '.' })) 'ok' }
    return $true
}
function Invoke-SigTest {
    $s = $state.Sig
    $to = Get-ORepRecipients ((Get-MailBoxAddrs $s.TestTo) -join '; ')
    if ($to.Ok.Count -ne 1 -or $to.Bad.Count -gt 0) { Set-Msg $s.SigStatus 'Upiši jednu ispravnu adresu za probni mejl.' 'err'; [void]$s.TestTo.Input.Focus(); return }
    if (-not (Save-Sig -Quiet)) { return }
    try {
        Invoke-OSql $s.Conn 'SET NOCOUNT ON; INSERT INTO dbo._Izvjestaji_Zahtjevi (acTip, acPrimaoci, acUserIns) OUTPUT inserted.anId VALUES (''TEST'', @t, @usr);' @{
            '@t' = (New-OVarchar $to.Ok[0] 200); '@usr' = (New-OVarchar $LoginUser 128) } 'table'
        $id = [int]$state.ORes.Tables[0].Rows[0]['anId']
    } catch { Set-Msg $s.SigStatus ('Greška, zahtjev nije upisan: ' + $_.Exception.Message) 'err'; return }
    $job = Start-ORepJob $s.Conn
    $res = Wait-ORepRequests $s.Conn @($id) $s.Win $(if ($job.Ok) { 120 } else { 960 }) $(if ($job.Ok) { 'Server šalje probni mejl...' } else { 'Čekam sljedeći krug servera (najviše 15 min)...' })
    if ($null -eq $res -or $res.Rows.Count -eq 0 -or $res.Rows[0]['adObradjeno'] -is [System.DBNull]) { Set-Msg $s.SigStatus 'Potpis je sačuvan; probni mejl šalje server u sljedećem krugu.' 'muted'; return }
    if ([string]$res.Rows[0]['acStatus'] -eq 'OK') { Set-Msg $s.SigStatus "Potpis je sačuvan i probni mejl je poslat na $($to.Ok[0]). Provjeri sanduče (i kako izgleda na telefonu)." 'ok' }
    else { Set-Msg $s.SigStatus ('Potpis je sačuvan, ali slanje NEUSPJELO: ' + [string]$res.Rows[0]['acPoruka']) 'err' }
}

# ---------- 3.68.0: preuzimanje potpisa (sablon za rucno podesavanje u mejl programu) ----------
# ZIP sa potpisom kakav ide uz mejlove (tekst, slike i baneri iz editora, bez napomene): <naziv>.htm + <naziv>.txt + folder
# <naziv>_files sa slikama (oblik foldera Signatures u Outlooku za Windows), <naziv> (jedan fajl).html sa slikama ugradjenim u
# fajl (otvori u browseru, Ctrl+A, Ctrl+C, zalijepi u editor potpisa) i Uputstvo.txt. Pravi se iz trenutnog stanja editora.
$SigExportName = 'Potpis'
function Get-SigImgExt([string]$type) {
    switch -regex ([string]$type) { 'gif' { return 'gif' } 'jpe?g' { return 'jpg' } 'bmp' { return 'bmp' } default { return 'png' } }
}
# HTML potpisa -> obican tekst (Outlook .txt potpis)
function ConvertTo-SigPlainText([string]$html) {
    $x = [regex]::Replace([string]$html, '(?is)<(script|style)\b.*?</\1>', '')
    $x = [regex]::Replace($x, '(?is)<img\b[^>]*\balt="([^"]+)"[^>]*>', ' $1 ')
    $x = [regex]::Replace($x, '(?i)<br\s*/?>|</p>|</div>|</tr>|</h\d>|</li>', "`r`n")
    $x = [regex]::Replace($x, '(?i)</td>', ' ')
    $x = [regex]::Replace($x, '(?s)<[^>]+>', '')
    $x = [System.Net.WebUtility]::HtmlDecode($x).Replace([string][char]0xA0, ' ')
    $x = [regex]::Replace($x, '[ \t]+(\r?\n)', '$1')
    $x = [regex]::Replace($x, '[ \t]{2,}', ' ')
    return ([regex]::Replace($x, '(\r?\n){3,}', "`r`n`r`n")).Trim()
}
# Fajlovi paketa: [ordered] relativna putanja -> byte[]; $images = @{ Cid; Type; Bytes } (samo slike na koje upucuje HTML)
function New-SigExportFiles([string]$html, $images, [string]$name) {
    if (-not $name) { $name = $SigExportName }
    $files = [ordered]@{}
    $dir = $name + '_files'
    $htm = [string]$html; $one = [string]$html
    $n = 0; $nb = 0; $pics = New-Object System.Collections.ArrayList
    foreach ($im in @($images)) {
        if ($null -eq $im -or -not ($im.Bytes -is [byte[]])) { continue }
        $cid = [string]$im.Cid
        if (-not $cid -or $html.IndexOf('cid:' + $cid, [StringComparison]::Ordinal) -lt 0) { continue }
        $ext = Get-SigImgExt ([string]$im.Type)
        if ($cid -like 'cerit-baner*') { $nb++; $fn = 'baner' + $(if ($cid -like 'cerit-baneri*') { 'i' } else { [string]$nb }) + '.' + $ext }
        else { $n++; $fn = 'slika' + $n + '.' + $ext }
        $mime = $(if ($im.Type) { [string]$im.Type } else { 'image/png' })
        $htm = $htm.Replace('cid:' + $cid, [Uri]::EscapeDataString($dir) + '/' + $fn)
        $one = $one.Replace('cid:' + $cid, 'data:' + $mime + ';base64,' + [Convert]::ToBase64String([byte[]]$im.Bytes))
        $files[$dir + '/' + $fn] = [byte[]]$im.Bytes
        [void]$pics.Add($fn)
    }
    $enc = New-Object System.Text.UTF8Encoding($false)
    $utf = { param([string]$x) [byte[]](@(0xEF, 0xBB, 0xBF) + $enc.GetBytes($x)) }      # UTF-8 sa BOM (Outlook i Notepad)
    $t = [System.Net.WebUtility]::HtmlEncode($name)
    $head = '<!DOCTYPE html>' + "`r`n" + '<html><head><meta http-equiv="Content-Type" content="text/html; charset=utf-8"><title>' + $t + '</title></head>' + "`r`n" + '<body style="margin:0">' + "`r`n"
    $tail = "`r`n</body></html>`r`n"
    $out = [ordered]@{}
    $out[$name + '.htm'] = & $utf ($head + $htm + $tail)
    $out[$name + '.txt'] = & $utf ((ConvertTo-SigPlainText $html) + "`r`n")
    $out[$name + ' (jedan fajl).html'] = & $utf ($head.Replace('<body style="margin:0">', '<body style="margin:0;padding:16px">') + $one + $tail)
    foreach ($k in $files.Keys) { $out[$k] = $files[$k] }
    $u = @(
        "Potpis iz Cer IT-a - ručno podešavanje u mejl programu"
        "======================================================"
        ""
        "Outlook za Windows (klasični)"
        "  1. Zatvori Outlook."
        "  2. Win+R, upiši  %APPDATA%\Microsoft\Signatures  i Enter (ako folder ne postoji, napravi ga)."
        "  3. Kopiraj u taj folder: `"$name.htm`", `"$name.txt`" i cijeli folder `"$dir`"."
        "  4. Otvori Outlook: Datoteka > Opcije > Pošta > Potpisi - izaberi `"$name`" za nove poruke i za odgovore."
        ""
        "Novi Outlook, Outlook na webu (Microsoft 365), Gmail i ostali"
        "  1. Otvori `"$name (jedan fajl).html`" u browseru (dvoklik)."
        "  2. Ctrl+A, pa Ctrl+C."
        "  3. U podešavanjima potpisa klikni u polje za potpis i Ctrl+V."
        "  4. Ako se slike ne zalijepe, ubaci ih dugmetom za sliku u editoru potpisa iz foldera `"$dir`"."
        ""
        "Napomene"
        "  - Linkovi na banerima i slikama ostaju kao u Cer IT-u."
        $(if (@($pics | Where-Object { $_ -like 'baneri.*' }).Count) { "  - Slajder banera je animirana GIF slika; neke verzije Outlooka za Windows prikazuju samo prvu sliku." })
        "  - Napravljeno u Cer IT-u $((Get-Date).ToString('dd.MM.yyyy HH:mm')); slika u potpisu: $($pics.Count)."
    ) | Where-Object { $null -ne $_ }
    $out['Uputstvo.txt'] = & $utf (($u -join "`r`n") + "`r`n")
    return $out
}
function Write-SigExportZip([string]$path, $files) {
    Add-Type -AssemblyName System.IO.Compression
    $fs = [IO.File]::Open($path, [IO.FileMode]::Create)
    try {
        $zip = New-Object System.IO.Compression.ZipArchive($fs, [System.IO.Compression.ZipArchiveMode]::Create)
        try {
            foreach ($k in $files.Keys) {
                $e = $zip.CreateEntry([string]$k, [System.IO.Compression.CompressionLevel]::Optimal)
                $st = $e.Open(); try { $b = [byte[]]$files[$k]; $st.Write($b, 0, $b.Length) } finally { $st.Dispose() }
            }
        } finally { $zip.Dispose() }
    } finally { $fs.Dispose() }
}
# Dugme "Preuzmi potpis...": isti potpis kao pri cuvanju (editor + baneri), u ZIP po izboru
function Invoke-SigDownload {
    $s = $state.Sig
    try { $html = ConvertTo-SigMailHtml $s.SigRtb } catch { Set-Msg $s.SigStatus ('Potpis se ne može pripremiti: ' + $_.Exception.Message) 'err'; return }
    $bn = $null
    try { $bn = Build-SigBanners $s.Ban } catch { Set-Msg $s.SigStatus ('Baneri se ne mogu pripremiti: ' + $_.Exception.Message) 'err'; return }
    $imgs = New-Object System.Collections.ArrayList
    foreach ($im in @($s.Images)) { [void]$imgs.Add($im) }
    if ($null -ne $bn) { $html += $bn.Html; foreach ($x in $bn.Rows) { [void]$imgs.Add($x) } }
    if (-not $html) { Set-Msg $s.SigStatus 'Potpis je prazan - nema šta da se preuzme.' 'err'; return }
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Title = 'Preuzmi potpis'
    $dlg.Filter = 'ZIP arhiva (*.zip)|*.zip'
    $dlg.DefaultExt = '.zip'; $dlg.AddExtension = $true
    $dlg.FileName = 'Potpis - Cer IT ' + (Get-Date).ToString('yyyy-MM-dd') + '.zip'
    $dir = $state.ExportDir
    if (-not $dir -or -not (Test-Path -LiteralPath $dir -PathType Container)) { $dir = [Environment]::GetFolderPath('MyDocuments') }
    $dlg.InitialDirectory = $dir
    if ($dlg.ShowDialog($s.Win) -ne $true) { return }
    try {
        $files = New-SigExportFiles $html $imgs $SigExportName
        Write-SigExportZip $dlg.FileName $files
    } catch { Set-Msg $s.SigStatus ('Potpis nije sačuvan: ' + $_.Exception.Message) 'err'; return }
    $state.ExportDir = Split-Path -Parent $dlg.FileName
    $np = @($files.Keys | Where-Object { $_ -like '*_files/*' }).Count
    Write-AuditLog "OPER    [$($s.Conn.Server) / $($s.Conn.Database)]  Izvjestaji: potpis preuzet u ZIP ($np slika)"
    Set-Msg $s.SigStatus ("Potpis je sačuvan: $($dlg.FileName) (slika: $np). U ZIP-u je Uputstvo.txt - Outlook za Windows, novi Outlook, web i Gmail.") 'ok'
    try { Start-Process explorer.exe ('/select,"' + $dlg.FileName + '"') } catch { }
}

# Stanje potpisa u bazi, jednom recenicom (kartice u Podesavanjima i Podesavanjima slanja)
function Get-SigStatusText($conn) {
    try {
        Invoke-OSql $conn "SET NOCOUNT ON; SELECT COL_LENGTH('dbo._Izvjestaji_Postavke', 'acPotpisHtml') AS Kol, CASE WHEN OBJECT_ID('dbo._Izvjestaji_PotpisSlike', 'U') IS NULL THEN 0 ELSE 1 END AS Tab;" @{} 'table' 30
        $c = $state.ORes.Tables[0].Rows[0]
        if ($c['Kol'] -is [System.DBNull] -or [int]$c['Tab'] -eq 0) { return 'Nije pripremljen u bazi: pokreni SETUP - Izvjestaji komercijalistima.sql.' }
        Invoke-OSql $conn "SET NOCOUNT ON; SELECT TOP 1 LEN(ISNULL(acPotpisHtml, N'')) AS Duzina, anPotpis AS Ukljucen, (SELECT COUNT(*) FROM dbo._Izvjestaji_PotpisSlike WHERE acTip LIKE 'image/%' AND acCid <> 'cerit-logo@cerovo' AND acCid NOT LIKE 'cerit-baner%') AS Slika, (SELECT COUNT(*) FROM dbo._Izvjestaji_PotpisSlike WHERE acTip = 'application/x-cerit-baner') AS Baneri FROM dbo._Izvjestaji_Postavke ORDER BY anId;" @{} 'table' 30
        if ($state.ORes.Tables[0].Rows.Count -eq 0) { return 'Nema podešavanja slanja (_Izvjestaji_Postavke).' }
        $v = $state.ORes.Tables[0].Rows[0]
        $bt = $(if ([int]$v['Baneri'] -gt 0) { ", baneri: $($v['Baneri'])" } else { '' })
        $p = $(if ([int]$v['Duzina'] -eq 0) { 'Potpis nije podešen' } elseif ([bool]$v['Ukljucen']) { "Potpis uključen (slika: $($v['Slika'])$bt)" } else { "Potpis podešen, ali isključen (slika: $($v['Slika'])$bt)" })
        $n = 'napomena: podrazumijevana'
        try {
            Invoke-OSql $conn "SET NOCOUNT ON; SELECT COL_LENGTH('dbo._Izvjestaji_Postavke', 'anNapomena') AS Nap;" @{} 'table' 30
            if (-not ($state.ORes.Tables[0].Rows[0]['Nap'] -is [System.DBNull])) {
                Invoke-OSql $conn 'SET NOCOUNT ON; SELECT TOP 1 anNapomena AS Ukljucena, CASE WHEN acNapomena IS NULL THEN 0 ELSE 1 END AS Svoja FROM dbo._Izvjestaji_Postavke ORDER BY anId;' @{} 'table' 30
                $r = $state.ORes.Tables[0].Rows[0]
                $n = $(if (-not [bool]$r['Ukljucena']) { 'napomena isključena' } elseif ([int]$r['Svoja'] -eq 1) { 'napomena: izmijenjena' } else { 'napomena: podrazumijevana' })
            }
        } catch { }
        return "$p; $n."
    } catch { return 'Stanje potpisa se ne može pročitati: ' + $_.Exception.Message }
}

# ---------- prozor ----------
function Show-SigDialog($conn, $owner) {
    $w = New-WpfWindow $sigXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $owner)
    $s = @{ Win = $w; Conn = $conn; Images = (New-Object System.Collections.ArrayList); Dirty = $false; NoSetup = $false; Loading = $false; ComboBusy = $false; NoteCols = $false
            Logo = $null; Ban = (New-SigBanState) }
    foreach ($n in @('SigBold', 'SigItalic', 'SigUnder', 'SigFont', 'SigSize', 'SigColor', 'SigImg', 'SigImgW', 'SigClear', 'SigRtb', 'SigImgInfo', 'SigNote', 'SigNoteOn', 'SigNoteReset', 'SigNoteHint',
                     'SigOn', 'SigTestTo', 'SigTest', 'SigStatus', 'SigSave', 'SigLogoImg', 'SigLogoNone', 'SigLogoInfo', 'SigLogoPick', 'SigLogoDel', 'SigBanImg', 'SigBanInfo', 'SigBanEdit', 'SigDownload')) { $s[$n] = $w.FindName($n) }
    $state.Sig = $s
    # raniji editor (TinyMCE) vise ne postoji - njegove raspakovane fajlove obrisi
    try { $old = Join-Path $cfgDir 'editor'; if (Test-Path -LiteralPath $old) { Remove-Item -LiteralPath $old -Recurse -Force -ErrorAction SilentlyContinue } } catch { }
    $first = (@(([string]$state.IniSaved['Operacije/EmailPrimaoci']) -split '[,;\s]+' | Where-Object { $_ }) | Select-Object -First 1)
    # adresa za probni mejl: cip sa predlozima iz Kontakata (3.28)
    $s.TestTo = New-MailBox $w $s.SigTestTo @(if ($first) { $first }) (Get-MailContacts $conn)
    # traka: podebljano / kurziv / podvuceno su Windows komande editora (i Ctrl+B / I / U)
    foreach ($b in @(@('SigBold', 'ToggleBold'), @('SigItalic', 'ToggleItalic'), @('SigUnder', 'ToggleUnderline'))) {
        $s[$b[0]].Command = [System.Windows.Documents.EditingCommands]::($b[1])
        $s[$b[0]].CommandTarget = $s.SigRtb
    }
    $s.SigFont.Add_SelectionChanged({
        $s = $state.Sig; if ($s.ComboBusy -or $this.SelectedIndex -le 0) { return }
        $v = [string]$this.SelectedItem.Content; $s.ComboBusy = $true; $this.SelectedIndex = 0; $s.ComboBusy = $false
        Set-SigProp ([System.Windows.Documents.TextElement]::FontFamilyProperty) ([System.Windows.Media.FontFamily]::new($v))
    })
    $s.SigSize.Add_SelectionChanged({
        $s = $state.Sig; if ($s.ComboBusy -or $this.SelectedIndex -le 0) { return }
        $pt = [double]::Parse([string]$this.SelectedItem.Content, $SigInv); $s.ComboBusy = $true; $this.SelectedIndex = 0; $s.ComboBusy = $false
        Set-SigProp ([System.Windows.Documents.TextElement]::FontSizeProperty) ($pt / 0.75)
    })
    $s.SigColor.Add_SelectionChanged({
        $s = $state.Sig; if ($s.ComboBusy -or $this.SelectedIndex -le 0) { return }
        $v = [string]$this.SelectedItem.Tag; $s.ComboBusy = $true; $this.SelectedIndex = 0; $s.ComboBusy = $false
        $br = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString($v))
        Set-SigProp ([System.Windows.Documents.TextElement]::ForegroundProperty) $br.psobject.BaseObject
    })
    $s.SigImgW.Add_SelectionChanged({
        $s = $state.Sig; if ($s.ComboBusy -or $this.SelectedIndex -le 0) { return }
        $t = [string]$this.SelectedItem.Content; $s.ComboBusy = $true; $this.SelectedIndex = 0; $s.ComboBusy = $false
        Set-SigImgWidth $(if ($t -match '^(\d+)') { [int]$Matches[1] } else { 0 })
    })
    $s.SigImg.Add_Click({ Add-SigImageFile })
    $s.SigClear.Add_Click({
        $s = $state.Sig
        if (-not (Test-SigDocEmpty $s.SigRtb) -and -not (Show-Confirm $s.Win 'Obriši potpis' 'Obrisati cijeli potpis iz editora? U bazi se mijenja tek na Sačuvaj.' 'Obriši' $true)) { return }
        $s.SigRtb.Document.Blocks.Clear(); $s.SigOn.IsChecked = $false; $s.Dirty = $true; Update-SigInfo
        Set-Msg $s.SigStatus 'Potpis je obrisan iz editora. Sačuvaj = ukloni ga i iz mejlova.' 'muted'
    })
    $s.SigRtb.Add_TextChanged({ $s = $state.Sig; if ($null -ne $s -and -not $s.Loading) { $s.Dirty = $true; Update-SigInfo } })
    $s.SigOn.Add_Click({ $state.Sig.Dirty = $true })
    $s.SigNote.Add_TextChanged({ $s = $state.Sig; if ($null -ne $s -and -not $s.Loading) { $s.Dirty = $true } })
    $s.SigNoteOn.Add_Click({ $state.Sig.Dirty = $true })
    $s.SigNoteReset.Add_Click({ $s = $state.Sig; $s.SigNote.Text = $SigNoteDefault; $s.SigNoteOn.IsChecked = $true; Set-Msg $s.SigStatus 'Vraćena je podrazumijevana napomena - klikni Sačuvaj.' 'muted' })
    $s.SigSave.Add_Click({ [void](Save-Sig) })
    $s.SigLogoPick.Add_Click({ Add-SigLogoFile })
    $s.SigLogoDel.Add_Click({ $s = $state.Sig; $s.Logo = $null; $s.Dirty = $true; Update-SigBrandUi; Set-Msg $s.SigStatus 'Logo je uklonjen - klikni Sačuvaj (u uglu kartica biće natpis CEROVO).' 'muted' })
    $s.SigBanEdit.Add_Click({ Show-SigBanDialog })
    Update-SigBrandUi
    $s.SigTest.Add_Click({ Invoke-SigTest })
    $s.SigDownload.Add_Click({ Invoke-SigDownload })                         # 3.68.0
    $w.Add_PreviewKeyDown({
        param($sender, $e)
        $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)
        if ($ctrl -and $e.Key -eq 'S') { $e.Handled = $true; [void](Save-Sig) }
    })
    $w.Add_Closing({
        param($sender, $e)
        $s = $state.Sig
        if ($s.Dirty -and -not $s.NoSetup -and -not (Show-Confirm $s.Win 'Nesačuvan potpis' 'Potpis je izmijenjen, a nije sačuvan. Zatvoriti bez čuvanja?' 'Zatvori bez čuvanja' $true)) { $e.Cancel = $true }
    })
    $w.Add_ContentRendered({ Import-SigFromDb })
    try { [void]$w.ShowDialog() } finally { $state.Sig = $null }
}
