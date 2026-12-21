
# ---------- Prozor artikla (dvoklik / Enter na artikal u Artiklima ili Webshopu) ----------
# $conn / $owner: kad se otvara iz drugog prozora (npr. stavka dokumenta, source D); tada se tabela Artikala ne osvjezava,
# a $state.ArtLastChanged kaze da li je artikal sacuvan.
function Show-OArticle([string]$ident, [string]$source, $conn = $null, $owner = $null) {          # source: A = Artikli, W = Webshop, P = Slike, D = dokument
    $state.ArtLastChanged = $false
    if ($null -eq $conn) { $conn = switch ($source) { 'W' { $state.OWConn } 'P' { $state.OPConn } default { $state.OAConn } } }
    if ($null -eq $conn -or -not $ident.Trim()) { return }
    $w = New-WpfWindow $artXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $(if ($null -ne $owner) { $owner } else { $oWin }))
    $a = @{ Win = $w; Ident = $ident.Trim(); Conn = $conn; Source = $source; Changed = $false; Loading = $false
            Row = $null; OrigName = ''; DescrDirty = $false; TechDirty = $false; FieldBoxes = @{}; FieldOrig = @{}
            AttrRows = (New-Object System.Collections.ArrayList); PicBytes = $null; PicChanged = $false; ValsTarget = $null; ValsCache = @{}
            ForceClose = $false; DescrHasRtf = $false; TechHasRtf = $false; PastePending = $null }
    foreach ($n in @('ArtThumb', 'ArtTitle', 'ArtSub', 'BadgeActiveText', 'BadgeWebText', 'ArtNav', 'ArtIdent', 'ArtName', 'ArtInfoGrid',
                     'RtbDescr', 'RtbTech', 'CountDescr', 'CountTech', 'PlainDescr', 'PlainTech', 'PreviewDescr', 'PreviewTech',
                     'RtfWarnDescr', 'RtfWarnTech', 'ArtFieldsPanel', 'ArtPicFit', 'ArtPicUpscale', 'ArtPicOptimize', 'ArtPicHint',
                     'ArtAttrSearch', 'ArtAttrFilled', 'ArtAttrInfo', 'ArtAttrPanel', 'ArtPicEmpty', 'ArtPicture', 'ArtPicInfo',
                     'ArtPicLoad', 'ArtPicSaveAs', 'ArtPicRemove', 'ArtStockGrid', 'ArtStockSum', 'ArtStatus',
                     'ArtSave', 'ArtClose', 'PopValsA', 'ValsSearchA', 'ValsInfoA', 'ValsListA',
                     'ArtCalcBuy', 'ArtCalcSell', 'ArtCalcPrices', 'ArtCalcGrid', 'ArtCalcBand', 'ArtCalcSum', 'ArtCalcOnly16', 'ArtCalcOnlyAkc')) {
        $a[$n] = $w.FindName($n)
    }
    $a.Pages = @($w.FindName('ArtPgBase'), $w.FindName('ArtPgDescr'), $w.FindName('ArtPgTech'), $w.FindName('ArtPgFields'),
                 $w.FindName('ArtPgAttr'), $w.FindName('ArtPgPic'), $w.FindName('ArtPgStock'), $w.FindName('ArtPgCalc'))
    $a.CalcTable = $null; $a.CalcBand = $null
    $state.Art = $a

    # kolone zaliha (kao u Pantheonu)
    foreach ($c in @(
        @{ Path = 'Skladiste';      Head = 'Skladište';        W = 1.3; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'NazivSkladista'; Head = 'Naziv skladišta';  W = 1.5; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
        @{ Path = 'MinZaliha';      Head = 'Min.';             W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N3' },
        @{ Path = 'OptZaliha';      Head = 'Opt.';             W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N3' },
        @{ Path = 'MaksZaliha';     Head = 'Maks.';            W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N3' },
        @{ Path = 'Zaliha';         Head = 'Zaliha';           W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N3' },
        @{ Path = 'Vrijednost';     Head = 'Vrijednost';       W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
        @{ Path = 'Rezervisano';    Head = 'Rezervisano';      W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N3' },
        @{ Path = 'Preostala';      Head = 'Preostala';        W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N3' },
        @{ Path = 'ZadnjaCijena';   Head = 'Zadnja cijena';    W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N4' },
        @{ Path = 'UZbiru';         Head = 'U zbiru';          W = 0.6; Cell = 'CellOn';     Hdr = 'HdrCenter' })) {
        [void]$a.ArtStockGrid.Columns.Add((New-TextColumn $c $w))
    }
    [void](Enable-CerColumnChooser $w $a.ArtStockGrid 'Artikal.Zalihe')

    # kalkulacija: cijene po skladistima sa grupama kolona (kao u Pantheonu)
    $calcMap = @{}
    foreach ($c in $ArtCalcCols) { $col = New-TextColumn $c $w; [void]$a.ArtCalcGrid.Columns.Add($col); $calcMap[$c.Path] = $col }
    $a.CalcBand = New-GridBand $a.ArtCalcGrid $a.ArtCalcBand $ArtCalcGroups $calcMap
    $a.ArtCalcGrid.add_LayoutUpdated([System.EventHandler]{ if ($state.Art) { Update-GridBand $state.Art.CalcBand } })
    $a.ArtCalcOnly16.Add_Click({ Update-OArtCalcFilter })
    $a.ArtCalcOnlyAkc.Add_Click({ Update-OArtCalcFilter })

    # meni
    $a.ArtNav.Add_SelectionChanged({
        param($s, $e)
        if (-not [object]::ReferenceEquals($e.OriginalSource, $state.Art.ArtNav)) { return }
        $i = $state.Art.ArtNav.SelectedIndex
        for ($k = 0; $k -lt $state.Art.Pages.Count; $k++) { Show-Visible $state.Art.Pages[$k] ($k -eq $i) }
    })
    # izmjene -> dugme Sacuvaj
    $a.ArtName.Add_TextChanged({ Update-OArtDirtyUi })
    $a.RtbDescr.Add_TextChanged({ if (-not $state.Art.Loading) { $state.Art.DescrDirty = $true }; Update-OArtEditorCount 'Descr'; Update-OArtDirtyUi })
    $a.RtbTech.Add_TextChanged({ if (-not $state.Art.Loading) { $state.Art.TechDirty = $true }; Update-OArtEditorCount 'Tech'; Update-OArtDirtyUi })
    # lijepljenje: samo tekst (kao u Pantheon TXT); liste iz Worda (• i tab) se poslije pretvore u liste uredjivaca
    foreach ($rtb in @($a.RtbDescr, $a.RtbTech)) {
        [System.Windows.DataObject]::AddPastingHandler($rtb, [System.Windows.DataObjectPastingEventHandler]{
            param($s, $e)
            $txt = $null
            if ($e.DataObject.GetDataPresent([System.Windows.DataFormats]::UnicodeText)) { $txt = [string]$e.DataObject.GetData([System.Windows.DataFormats]::UnicodeText) }
            if ($null -eq $txt) { return }
            $e.DataObject = New-Object System.Windows.DataObject([System.Windows.DataFormats]::UnicodeText, $txt)
            $e.FormatToApply = [System.Windows.DataFormats]::UnicodeText
            if ($txt -match '(?m)^\t*(?:[\u2022\u00B7\u25AA\u25E6\u25CF\u25A0\uF0B7\uF0A7]|\d+[.)]\t)') {
                $state.Art.PastePending = [string]$s.Name
                Invoke-Later $state.Art.Win { Repair-OArtPaste }
            }
        })
    }
    $a.PreviewDescr.Add_Click({ Set-OArtPreview 'Descr' })
    $a.PreviewTech.Add_Click({ Set-OArtPreview 'Tech' })
    # X u poljima prozora
    foreach ($tb in @($a.ArtName, $a.ArtAttrSearch, $a.ValsSearchA)) { Add-OClearButton $tb $w }
    # atributi: pretraga, samo popunjeni
    $a.ArtAttrSearch.Add_TextChanged({ Update-OArtAttrFilter })
    $a.ArtAttrFilled.Add_Click({ Update-OArtAttrFilter })
    # slika
    $a.ArtPicLoad.Add_Click({ Import-OArtPicture })
    $a.ArtPicSaveAs.Add_Click({ Export-OArtPicture })
    $a.ArtPicFit.Content = "Prilagodi na $PicSize × $PicSize px (JPG, bijela pozadina)"
    $a.ArtPicUpscale.Content = "Uvećaj manje slike do $PicSize × $PicSize px"
    $a.ArtPicHint.Text = "Kao u EksportSlika: proporcije se čuvaju, slika se nikad ne siječe, višak se popunjava bijelom; JPG kvalitet $PicQuality, bez EXIF podataka. " +
                         "Ako je slika već JPG tačno $PicSize × $PicSize i manja, ostaje original. Nova slika se upisuje tek na Sačuvaj izmjene."
    $a.ArtPicOptimize.Add_Click({ Optimize-OArtPicture })
    $a.ArtPicRemove.Add_Click({
        $s = $state.Art
        if ($null -eq $s.PicBytes) { return }
        $s.PicBytes = $null; $s.PicChanged = $true
        Set-OArtPicture $null
        Update-OArtDirtyUi
    })
    # lista postojecih vrijednosti
    $a.ValsSearchA.Add_TextChanged({ Set-OArtValsFilter })
    $a.ValsListA.Add_MouseLeftButtonUp({ Complete-OArtVals })
    $a.ValsListA.Add_PreviewKeyDown({ param($s, $e) if ($e.Key -eq 'Return') { Complete-OArtVals; $e.Handled = $true } })
    $a.ValsSearchA.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'Down' -and $state.Art.ValsListA.Items.Count -gt 0) { $state.Art.ValsListA.SelectedIndex = 0; [void]$state.Art.ValsListA.Focus(); $e.Handled = $true }
        if ($e.Key -eq 'Return' -and $state.Art.ValsListA.Items.Count -gt 0) { $state.Art.ValsListA.SelectedIndex = 0; Complete-OArtVals; $e.Handled = $true }
    })
    # cuvanje / zatvaranje
    $a.ArtSave.Add_Click({ Invoke-OArtSave })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if ((Test-CtrlDown) -and $e.Key -eq 'S') { Invoke-OArtSave; $e.Handled = $true }
    })
    $w.Add_Closing({
        param($s, $e)
        $art = $state.Art
        if ($null -eq $art -or $art.ForceClose) { return }
        $n = (Get-OArtChanges).Count
        if ($n -gt 0) {
            if (-not (Show-Confirm $art.Win 'Nesačuvane izmjene' "Ima nesačuvanih izmjena ($n). Zatvoriti prozor bez čuvanja?" 'Zatvori bez čuvanja' $true)) { $e.Cancel = $true }
        }
    })
    $w.Add_ContentRendered({ Update-OArtModal; $state.Art.ArtNav.SelectedIndex = 0; [void]$state.Art.ArtName.Focus() })

    [void]$w.ShowDialog()
    $changed = $a.Changed
    $state.Art = $null
    $state.ArtLastChanged = [bool]$changed
    if ($changed) {
        switch ($source) { 'W' { Update-OWeb } 'P' { Update-OPicRow $a.Ident } 'D' { } default { Update-OArtRow $a.Ident } }
    }
}

# Ucitavanje (i ponovno ucitavanje poslije cuvanja)
function Update-OArtModal {
    $a = $state.Art
    $sw = Get-OArtStockWh                                                    # Artikli - Zaliha iz objekata (3.41.0)
    $prm = @{ '@id' = (New-OVarchar $a.Ident 16); '@skl' = (New-OXmlParam $StockWarehouses); '@sklz' = (New-OXmlParam $sw.List); '@zsve' = [int]$sw.All }
    Set-Busy $a.Win $true
    try {
        Invoke-OSql $a.Conn $sqlOpArtOne $prm 'table' 60
        $ds = $state.ORes
        if ($ds.Tables[0].Rows.Count -eq 0) { Set-Msg $a.ArtStatus "Artikal $($a.Ident) nije pronađen (možda je obrisan)." 'err'; return }
        $r = $ds.Tables[0].Rows[0]
        $a.Row = $r
        $a.Loading = $true
        $sv = { param($v) if ($v -is [System.DBNull] -or $null -eq $v) { '' } else { ([string]$v).Trim() } }
        $name = & $sv $r['acName']
        $a.Win.Title = "Cer IT - Artikal $($a.Ident)"
        $a.ArtTitle.Text = "$($a.Ident)    $name"
        $a.ArtSub.Text = (@("Klasifikacija $(& $sv $r['acClassif'])", "JM $(& $sv $r['acUM'])", "Dobavljač $(& $sv $r['acSupplier'])") -join '    ·    ')
        $act = ((& $sv $r['acActive']) -eq 'T'); $web = ((& $sv $r['acWebShopItem']) -eq 'T')
        $a.BadgeActiveText.Text = $(if ($act) { 'Aktivan' } else { 'Neaktivan' })
        $a.BadgeActiveText.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($act) { 'OkBrush' } else { 'ErrBrush' }))
        $a.BadgeWebText.Text = $(if ($web) { 'Webshop' } else { 'Nije na webshopu' })
        $a.BadgeWebText.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($web) { 'AccentTextBrush' } else { 'MutedBrush' }))
        # osnovni podaci
        $a.ArtIdent.Text = $a.Ident
        $a.ArtName.Text = $name
        $a.OrigName = $name
        $barcodes = @($ds.Tables[1].Rows | ForEach-Object { ([string]$_['Barkod']).Trim() })
        $dt = { param($v) if ($v -is [System.DBNull] -or $null -eq $v) { '-' } else { ([datetime]$v).ToString('dd.MM.yyyy HH:mm') } }
        $usr = { param($login, $name)
                 $l = ([string]$login).Trim(); $n = ([string]$name).Trim()
                 if (-not $l) { '-' } elseif ($n -and $n -ne $l) { "$l   ($n)" } else { $l } }
        Set-OArtInfo @(
            @('Klasifikacija', (& $sv $r['acClassif'])), @('Jedinica mjere', (& $sv $r['acUM'])),
            @('Primarni dobavljač', (& $sv $r['acSupplier'])), @('Dobavljačeva šifra', (& $sv $r['acCode'])),
            @('Barkod', $(if ($barcodes.Count -gt 0) { $barcodes -join ', ' } else { '-' })),
            @('Webshop', $(if ($web) { 'DA' } else { 'NE' })), @('Aktivan', $(if ($act) { 'DA' } else { 'NE' })),
            @('Unio', (& $usr $r['UserIns'] $r['UserInsName'])), @('Unesen', (& $dt $r['adTimeIns'])),
            @('Zadnji izmijenio', (& $usr $r['UserChg'] $r['UserChgName'])), @('Zadnja izmjena', (& $dt $r['adTimeChg'])))
        # opis i tehnoloski postupak: obican tekst (TXT u Pantheonu). RTF zapis se ne koristi (sajt ga prikazuje kao kodiran tekst).
        $a.RtbDescr.Document = New-OPlainDocument ([string]$(if ($r['acDescr'] -is [System.DBNull]) { '' } else { $r['acDescr'] }))
        $a.RtbTech.Document  = New-OPlainDocument ([string]$(if ($r['acTechProcedure'] -is [System.DBNull]) { '' } else { $r['acTechProcedure'] }))
        $a.DescrHasRtf = ($r['acDescrRTF'] -is [byte[]] -and $r['acDescrRTF'].Length -gt 0)
        $a.TechHasRtf  = ($r['acTechProcedureRTF'] -is [byte[]] -and $r['acTechProcedureRTF'].Length -gt 0)
        Show-Visible $a.RtfWarnDescr $a.DescrHasRtf
        Show-Visible $a.RtfWarnTech $a.TechHasRtf
        $a.DescrDirty = $false; $a.TechDirty = $false
        foreach ($pv in @('Descr', 'Tech')) { $a["Preview$pv"].IsChecked = $false; Set-OArtPreview $pv }
        Update-OArtEditorCount 'Descr'; Update-OArtEditorCount 'Tech'
        # polja po zelji
        Set-OArtFields $r
        # atributi
        Set-OArtAttrs $ds.Tables[2]
        # slika
        $pic = $r['acPicture']
        $a.PicBytes = $null
        if ($pic -is [byte[]] -and $pic.Length -gt 0) { $a.PicBytes = $pic }
        $a.PicChanged = $false
        Set-OArtPicture $a.PicBytes
        # zaliha
        $st = $ds.Tables[3]
        $a.ArtStockGrid.ItemsSource = $st.DefaultView
        $sum16 = 0.0; $sumAll = 0.0; $res = 0.0
        foreach ($sr in $st.Rows) {
            $q = [double]$sr['Zaliha']; $sumAll += $q; $res += [double]$sr['Rezervisano']
            if ([string]$sr['UZbiru'] -eq 'DA') { $sum16 += $q }
        }
        $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
        $zw = Get-OArtStockWh
        $zl = $(if ($zw.All) { 'svim objektima' } elseif ($state.OAWh.Mode -eq 'LIST') { "izabranim objektima ($($zw.List.Count))" } else { "podrazumijevanim objektima ($($zw.List.Count))" })
        $a.ArtStockSum.Text = "Zbir u $($zl): $($sum16.ToString('N3', $en))    |    svi objekti: $($sumAll.ToString('N3', $en))    |    rezervisano: $($res.ToString('N3', $en))    |    objekata sa zapisom: $($st.Rows.Count)"
        # kalkulacija
        Set-OArtCalc $ds
        $a.Loading = $false
        Update-OArtDirtyUi
    }
    catch { $a.Loading = $false; Set-Msg $a.ArtStatus ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $a.Win $false }
}


# ---------- Kalkulacija artikla (samo pregled): tHE_SetItem + tHE_SetItemPriceForWrh ----------
# Grupe kolona iznad tabele (kao u Pantheonu), opsta verzija: $bs = @{ Grid; Groups; Scroll }
function New-GridBand($grid, $canvas, $groups, $byPath) {      # $byPath: putanja kolone -> kolona tabele
    $bs = @{ Grid = $grid; Groups = (New-Object System.Collections.ArrayList); Scroll = $null }
    foreach ($g in $groups) {
        $b = New-Object System.Windows.Controls.Border
        $b.Height = 30
        $b.BorderThickness = New-Object System.Windows.Thickness(0, 0, 1, 1)
        $b.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
        $tb = New-Object System.Windows.Controls.TextBlock
        $tb.Text = $g[0]; $tb.FontSize = 12; $tb.FontWeight = [System.Windows.FontWeights]::SemiBold
        $tb.HorizontalAlignment = 'Center'; $tb.VerticalAlignment = 'Center'; $tb.TextTrimming = 'CharacterEllipsis'
        $tb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $b.Child = $tb
        [void]$canvas.Children.Add($b)
        [void]$bs.Groups.Add(@{ Border = $b; First = $byPath[$g[1]]; Last = $byPath[$g[2]] })
    }
    return $bs
}
function Update-GridBand($bs) {
    if ($null -eq $bs -or $null -eq $bs.Groups) { return }
    if ($null -eq $bs.Scroll) { try { $bs.Scroll = $bs.Grid.Template.FindName('DG_ScrollViewer', $bs.Grid) } catch { } }
    $off = 0.0
    if ($null -ne $bs.Scroll) { $off = $bs.Scroll.HorizontalOffset }
    $x = 0.0; $pos = @{}
    foreach ($c in @($bs.Grid.Columns | Sort-Object DisplayIndex)) {
        if ($c.Visibility -ne [System.Windows.Visibility]::Visible) { continue }
        $pos[$c] = @($x, $c.ActualWidth); $x += $c.ActualWidth
    }
    foreach ($g in $bs.Groups) {
        if ($null -eq $g.First -or -not $pos.ContainsKey($g.First) -or -not $pos.ContainsKey($g.Last)) { continue }
        $left = $pos[$g.First][0] - $off
        $w = [Math]::Max(0, $pos[$g.Last][0] + $pos[$g.Last][1] - $pos[$g.First][0])
        if ([System.Windows.Controls.Canvas]::GetLeft($g.Border) -ne $left) { [System.Windows.Controls.Canvas]::SetLeft($g.Border, $left) }
        if ($g.Border.Width -ne $w) { $g.Border.Width = $w }
    }
}

# Kolone cijena po skladistima i grupe iznad njih
$ArtCalcCols = @(
    @{ Path = 'Skladiste';  Head = 'Skladište';       W = 1.6;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Formula';    Head = 'Formula';         W = 0.5;  Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Valuta';     Head = 'Valuta';          W = 0.45; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'SaPDV';      Head = 'Cijena';          W = 0.7;  Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N4' },
    @{ Path = 'MarzaBez';   Head = 'Marža %';         W = 0.55; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'BezPDV';     Head = 'Cijena';          W = 0.7;  Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N4' },
    @{ Path = 'NabCijena';  Head = 'Cijena';          W = 0.65; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N4' },
    @{ Path = 'MinMarza';   Head = 'Marža %';         W = 0.55; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'MinCijena';  Head = 'Cijena';          W = 0.65; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N4' },
    @{ Path = 'Marza3';     Head = 'Marža %';         W = 0.55; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'Cijena3';    Head = 'Cijena';          W = 0.65; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N4' },
    @{ Path = 'SastMarza';  Head = 'Marža %';         W = 0.55; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'SastCijena'; Head = 'Cijena';          W = 0.65; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N4' },
    @{ Path = 'Popust';     Head = 'Popust';          W = 0.5;  Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'AkcijaOd';   Head = 'Od';              W = 0.7;  Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'AkcijaDo';   Head = 'Do';              W = 0.7;  Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'AkcijaSada'; Head = 'Sada';            W = 0.45; Cell = 'CellOn';     Hdr = 'HdrCenter' },
    @{ Path = 'AkcCijena';  Head = 'Akcijska cijena'; W = 0.75; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N4' },
    @{ Path = 'AkcMP';      Head = 'Maloprodajna';    W = 0.75; Cell = 'CellRight';  Hdr = 'HdrRight'; Fmt = 'N4' },
    @{ Path = 'Izmijenjeno'; Head = 'Izmijenjeno';    W = 0.95; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' },
    @{ Path = 'Izmijenio';  Head = 'Izmijenio';       W = 0.7;  Cell = 'CellLeft';   Hdr = 'HdrLeft' }
)
$ArtCalcGroups = @(@('Osnovni podaci', 'Skladiste', 'Valuta'), @('Prodajna sa PDV', 'SaPDV', 'SaPDV'), @('Prodajna bez PDV', 'MarzaBez', 'BezPDV'),
                   @('Nab. cijena', 'NabCijena', 'NabCijena'), @('Minimalna cijena', 'MinMarza', 'MinCijena'), @('Cijena 3', 'Marza3', 'Cijena3'),
                   @('Sastavnica', 'SastMarza', 'SastCijena'), @('Akcijski popust', 'Popust', 'AkcijaSada'), @('Akcijska cijena', 'AkcCijena', 'AkcMP'),
                   @('Zadnja izmjena', 'Izmijenjeno', 'Izmijenio'))

# Parovi naziv / vrijednost (vrijednost se moze oznaciti i kopirati)
function Set-OArtCalcPairs($grid, $pairs) {
    $grid.Children.Clear(); $grid.RowDefinitions.Clear(); $grid.ColumnDefinitions.Clear()
    foreach ($w in @('Auto', '*')) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        $cd.Width = $(if ($w -eq '*') { New-Object System.Windows.GridLength(1, 'Star') } else { [System.Windows.GridLength]::Auto })
        [void]$grid.ColumnDefinitions.Add($cd)
    }
    $i = 0
    foreach ($p in $pairs) {
        [void]$grid.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition))
        $l = New-Object System.Windows.Controls.TextBlock
        $l.Text = $p[0]; $l.FontSize = 12; $l.Margin = New-Object System.Windows.Thickness(0, 5, 14, 5); $l.VerticalAlignment = 'Center'
        $l.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $v = New-Object System.Windows.Controls.TextBox
        $v.Style = $state.Art.Win.FindResource('CopyText')
        $v.Text = $(if ($p[1]) { [string]$p[1] } else { '-' }); $v.Margin = New-Object System.Windows.Thickness(0, 5, 0, 5); $v.VerticalAlignment = 'Center'
        if ($p.Count -gt 2 -and $p[2]) { $v.FontWeight = [System.Windows.FontWeights]::SemiBold }
        [System.Windows.Controls.Grid]::SetRow($l, $i); [System.Windows.Controls.Grid]::SetRow($v, $i); [System.Windows.Controls.Grid]::SetColumn($v, 1)
        [void]$grid.Children.Add($l); [void]$grid.Children.Add($v)
        $i++
    }
}
# Tabela cijena artikla: cijena, marza %, razlika (cijena - bruto nabavna)
function Set-OArtCalcPrices($grid, $rows) {
    $grid.Children.Clear(); $grid.RowDefinitions.Clear(); $grid.ColumnDefinitions.Clear()
    foreach ($w in @('Auto', '*', '*', '*')) {
        $cd = New-Object System.Windows.Controls.ColumnDefinition
        $cd.Width = $(if ($w -eq '*') { New-Object System.Windows.GridLength(1, 'Star') } else { [System.Windows.GridLength]::Auto })
        [void]$grid.ColumnDefinitions.Add($cd)
    }
    $all = @(, @('', 'Cijena', 'Marža %', 'Razlika')) + $rows
    for ($i = 0; $i -lt $all.Count; $i++) {
        [void]$grid.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition))
        for ($c = 0; $c -lt 4; $c++) {
            if ($i -eq 0 -or $c -eq 0) {
                $e = New-Object System.Windows.Controls.TextBlock
                $e.Text = [string]$all[$i][$c]; $e.FontSize = 12
                $e.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
                if ($i -eq 0) { $e.FontWeight = [System.Windows.FontWeights]::SemiBold; $e.HorizontalAlignment = 'Right' }
            } else {
                $e = New-Object System.Windows.Controls.TextBox
                $e.Style = $state.Art.Win.FindResource('CopyText'); $e.Text = [string]$all[$i][$c]; $e.TextAlignment = 'Right'
            }
            $e.Margin = New-Object System.Windows.Thickness($(if ($c -eq 0) { 0 } else { 10 }), 5, 0, 5); $e.VerticalAlignment = 'Center'
            [System.Windows.Controls.Grid]::SetRow($e, $i); [System.Windows.Controls.Grid]::SetColumn($e, $c)
            [void]$grid.Children.Add($e)
        }
    }
}
function Set-OArtCalc($ds) {
    $a = $state.Art
    if ($ds.Tables.Count -lt 6) { return }
    $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
    $nul = { param($v) ($null -eq $v -or $v -is [System.DBNull]) }
    $n = { param($v, [int]$d) if (& $nul $v) { '-' } else { ([double]$v).ToString("N$d", $en) } }
    $s = { param($v) if (& $nul $v) { '' } else { ([string]$v).Trim() } }
    $dd = { param($v) if (& $nul $v) { '' } else { ([datetime]$v).ToString('dd.MM.yyyy') } }
    $ctl = { param($v) if (& $nul $v) { '-' } elseif ([double]$v -eq -1) { '-1  (nema kontrole)' } else { ([double]$v).ToString('N2', $en) } }
    if ($ds.Tables[4].Rows.Count -gt 0) {
        $k = $ds.Tables[4].Rows[0]
        $reb = (& $n $k['anRebate'] 2)
        foreach ($x in @('anBuyRebate2', 'anBuyRebate3')) { if (-not (& $nul $k[$x]) -and [double]$k[$x] -ne 0) { $reb += '  +  ' + (& $n $k[$x] 2) } }
        Set-OArtCalcPairs $a.ArtCalcBuy @(
            @('Dobavljačeva cijena', "$(& $n $k['anPriceSupp'] 4)  $(& $s $k['acPurchCurr'])"),
            @('Rabat %', $reb),
            @('Neto u našoj valuti', (& $n $k['anPrice'] 4)),
            @('Ulazni PDV', "$(& $s $k['acVATCodeReceive'])   $(& $n $k['anVATReceive'] 2) %"),
            @('Transport %', (& $n $k['anTransport'] 2)),
            @('Carina %', (& $n $k['anDuty'] 2)),
            @('Direktni troškovi', (& $n $k['anDirectCost'] 4)),
            @('Odstupanje od stalne cijene', (& $n $k['anFixPriceDiff'] 4)),
            @('Bruto u našoj valuti', (& $n $k['anBuyPrice'] 4), $true),
            @('Proizvodna cijena', (& $n $k['anProdPrice'] 4)))
        $akcP = $(if ((& $nul $k['anDiscountPrice']) -or [double]$k['anDiscountPrice'] -lt 0) { 'nema' } else { & $n $k['anDiscountPrice'] 4 })
        $akcM = $(if ((& $nul $k['anDiscountPriceRT']) -or [double]$k['anDiscountPriceRT'] -lt 0) { 'nema' } else { & $n $k['anDiscountPriceRT'] 4 })
        $per = (@((& $dd $k['adDiscountBegin']), (& $dd $k['adDiscountEnd'])) | Where-Object { $_ }) -join '  -  '
        Set-OArtCalcPairs $a.ArtCalcSell @(
            @('Valuta', (& $s $k['acCurrency'])),
            @('Formula / Formula MP', ((@((& $s $k['acFormula']), (& $s $k['acFormulaRT'])) | ForEach-Object { if ($_) { $_ } else { '-' } }) -join '  /  ')),
            @('PDV', "$(& $s $k['acVATCode'])   $(& $n $k['anVAT'] 2) %"),
            @('Akciza', (& $n $k['anExcise'] 4)),
            @('Prodajna sa PDV', (& $n $k['anSalePrice'] 4), $true),
            @('Minimalna marža', (& $ctl $k['anMinMargin'])),
            @('Maksimalni rabat', (& $ctl $k['anMaxRebate'])),
            @('Akcijski popust %', (& $n $k['anDiscount'] 2)),
            @('Akcijska cijena / MPC', "$akcP  /  $akcM"),
            @('Akcija od - do', $(if ($per) { $per } else { '-' })))
        $bruto = $(if (& $nul $k['anBuyPrice']) { 0.0 } else { [double]$k['anBuyPrice'] })
        $pr = { param($lbl, $p, $m) @($lbl, (& $n $k[$p] 4), (& $n $k[$m] 2), $(if (& $nul $k[$p]) { '-' } else { ([double]$k[$p] - $bruto).ToString('N4', $en) })) }
        Set-OArtCalcPrices $a.ArtCalcPrices @((& $pr 'Prodajna bez PDV' 'anRTPrice' 'anRTPriceP'), (& $pr 'Minimalna cijena' 'anWSPrice' 'anWSPriceP'),
                                              (& $pr 'Cijena 3' 'anWSPrice2' 'anWSPrice2P'), (& $pr 'Sastavnica' 'anPrStPrice' 'anPrStPriceP'))
    }
    $t = $ds.Tables[5]
    $a.CalcTable = $t
    $a.ArtCalcGrid.ItemsSource = $t.DefaultView
    Update-OArtCalcFilter
}
function Update-OArtCalcFilter {
    $a = $state.Art
    if ($null -eq $a -or $null -eq $a.CalcTable) { return }
    $f = @()
    if ($a.ArtCalcOnly16.IsChecked -eq $true) { $f += "UZbiru = 'DA'" }
    if ($a.ArtCalcOnlyAkc.IsChecked -eq $true) { $f += "AkcijaSada = 'DA'" }
    Set-CerRowFilter $a.CalcTable.DefaultView ($f -join ' AND ')
    $v = $a.CalcTable.DefaultView
    $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
    $akc = @($a.CalcTable.Rows | Where-Object { [string]$_['AkcijaSada'] -eq 'DA' }).Count
    $prices = @($a.CalcTable.Rows | ForEach-Object { [double]$_['SaPDV'] } | Where-Object { $_ -gt 0 } | Sort-Object)
    $rng = $(if ($prices.Count -gt 0) { "prodajna sa PDV od $($prices[0].ToString('N4', $en)) do $($prices[-1].ToString('N4', $en))" } else { 'bez prodajne cijene' })
    $a.ArtCalcSum.Text = "Prikazano skladišta: $($v.Count) od $($a.CalcTable.Rows.Count)    |    sa akcijom danas: $akc    |    $rng"
}

function Set-OArtInfo($pairs) {
    $g = $state.Art.ArtInfoGrid
    $g.Children.Clear(); $g.RowDefinitions.Clear()
    $i = 0
    foreach ($p in $pairs) {
        [void]$g.RowDefinitions.Add((New-Object System.Windows.Controls.RowDefinition))
        $l = New-Object System.Windows.Controls.TextBlock
        $l.Text = $p[0]; $l.FontSize = 12; $l.Margin = New-Object System.Windows.Thickness(0, 5, 12, 5)
        $l.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $v = New-Object System.Windows.Controls.TextBlock
        $v.Text = $(if ($p[1]) { $p[1] } else { '-' }); $v.Margin = New-Object System.Windows.Thickness(0, 5, 0, 5); $v.TextWrapping = 'Wrap'
        [System.Windows.Controls.Grid]::SetRow($l, $i); [System.Windows.Controls.Grid]::SetRow($v, $i); [System.Windows.Controls.Grid]::SetColumn($v, 1)
        [void]$g.Children.Add($l); [void]$g.Children.Add($v)
        $i++
    }
}

# ---- uredjivac: obican tekst kao TXT u Pantheonu ----
# Dokument -> tekst: paragraf = red, lista sa tackama = "•<tab>tekst", numerisana = "1.<tab>tekst", podlista = tab vise.
function Convert-OFlowToText($doc) {
    $sb = New-Object System.Text.StringBuilder
    Add-OBlocksText $sb $doc.Blocks 0
    return ($sb.ToString() -replace '(\r\n)+$', '')
}
function Add-OBlocksText($sb, $blocks, [int]$level) {
    $ind = "`t" * $level
    foreach ($b in @($blocks)) {
        if ($b -is [System.Windows.Documents.Paragraph]) {
            $t = (New-Object System.Windows.Documents.TextRange($b.ContentStart, $b.ContentEnd)).Text
            [void]$sb.Append($ind + $t + "`r`n")
        }
        elseif ($b -is [System.Windows.Documents.List]) {
            $n = [int]$b.StartIndex
            $numbered = @('Decimal', 'LowerLatin', 'UpperLatin', 'LowerRoman', 'UpperRoman') -contains [string]$b.MarkerStyle
            foreach ($li in @($b.ListItems)) {
                $marker = $(if ($numbered) { "$n." } else { [string][char]0x2022 })
                $first = $true
                foreach ($ib in @($li.Blocks)) {
                    if ($first -and $ib -is [System.Windows.Documents.Paragraph]) {
                        $t = (New-Object System.Windows.Documents.TextRange($ib.ContentStart, $ib.ContentEnd)).Text
                        [void]$sb.Append($ind + $marker + "`t" + $t + "`r`n")
                    } else {
                        if ($first) { [void]$sb.Append($ind + $marker + "`r`n") }
                        Add-OBlocksText $sb @($ib) ($level + 1)
                    }
                    $first = $false
                }
                $n++
            }
        }
        elseif ($b -is [System.Windows.Documents.Section]) { Add-OBlocksText $sb $b.Blocks $level }
        else {
            $t = (New-Object System.Windows.Documents.TextRange($b.ContentStart, $b.ContentEnd)).Text
            [void]$sb.Append($ind + $t + "`r`n")
        }
    }
}
# Tekst -> dokument (redovi sa •/tab i 1./tab postaju liste, tabovi ispred = podliste)
function New-OPlainDocument([string]$text) {
    $doc = New-Object System.Windows.Documents.FlowDocument
    $doc.PagePadding = New-Object System.Windows.Thickness(0)
    $ps = New-Object System.Windows.Style([System.Windows.Documents.Paragraph])
    $ps.Setters.Add((New-Object System.Windows.Setter([System.Windows.Documents.Block]::MarginProperty, (New-Object System.Windows.Thickness(0)))))
    $doc.Resources.Add([System.Windows.Documents.Paragraph], $ps)
    $stack = New-Object System.Collections.ArrayList
    $rx = [regex]'^(\t*)(?:([\u2022\u00B7\u25AA\u25E6\u25CF\u25A0\uF0B7\uF0A7])[ \t]*|(\d+)[.)]\t)(.*)$'
    $lines = ($text -replace "`r`n", "`n" -replace "`r", "`n") -split "`n"
    foreach ($line in $lines) {
        $m = $rx.Match($line)
        if ($m.Success) {
            $lvl = $m.Groups[1].Value.Length
            $kind = $(if ($m.Groups[2].Success) { 'B' } else { 'N' })
            while ($stack.Count -gt 0) {
                $top = $stack[$stack.Count - 1]
                if ($top.Level -gt $lvl -or ($top.Level -eq $lvl -and $top.Kind -ne $kind)) { $stack.RemoveAt($stack.Count - 1) } else { break }
            }
            if ($stack.Count -eq 0 -or $stack[$stack.Count - 1].Level -lt $lvl) {
                $list = New-Object System.Windows.Documents.List
                if ($kind -eq 'B') { $list.MarkerStyle = [System.Windows.TextMarkerStyle]::Disc }
                else { $list.MarkerStyle = [System.Windows.TextMarkerStyle]::Decimal; $list.StartIndex = [Math]::Max(1, [int]$m.Groups[3].Value) }
                $list.Margin = New-Object System.Windows.Thickness(0)
                $parentItem = $null
                if ($stack.Count -gt 0) { $parentItem = $stack[$stack.Count - 1].List.ListItems.LastListItem }
                if ($null -ne $parentItem) { $parentItem.Blocks.Add($list) } else { $doc.Blocks.Add($list) }
                [void]$stack.Add(@{ List = $list; Level = $lvl; Kind = $kind })
            }
            $p = New-Object System.Windows.Documents.Paragraph
            if ($m.Groups[4].Value) { $p.Inlines.Add((New-Object System.Windows.Documents.Run($m.Groups[4].Value))) }
            $stack[$stack.Count - 1].List.ListItems.Add((New-Object System.Windows.Documents.ListItem($p)))
        } else {
            $stack.Clear()
            $p = New-Object System.Windows.Documents.Paragraph
            if ($line) { $p.Inlines.Add((New-Object System.Windows.Documents.Run($line))) }
            $doc.Blocks.Add($p)
        }
    }
    return $doc
}
function Get-OArtPlain($rtb) { return (Convert-OFlowToText $rtb.Document) }
# Poslije lijepljenja teksta sa listama (Word: • i tab): pretvori ih u liste uredjivaca
function Repair-OArtPaste {
    $a = $state.Art
    if ($null -eq $a -or -not $a.PastePending) { return }
    $which = $(if ($a.PastePending -eq 'RtbTech') { 'Tech' } else { 'Descr' })
    $a.PastePending = $null
    $rtb = $a["Rtb$which"]
    $rtb.Document = New-OPlainDocument (Convert-OFlowToText $rtb.Document)
    $rtb.CaretPosition = $rtb.Document.ContentEnd
    $a["${which}Dirty"] = $true
    Update-OArtEditorCount $which
    Update-OArtDirtyUi
}
function Set-OArtPreview([string]$which) {
    $a = $state.Art
    $on = ($a["Preview$which"].IsChecked -eq $true)
    if ($on) { $a["Plain$which"].Text = Convert-OFlowToText $a["Rtb$which"].Document }
    Show-Visible $a["Plain$which"] $on
    Show-Visible $a["Rtb$which"] (-not $on)
}
function Update-OArtEditorCount([string]$which) {
    $a = $state.Art
    if ($null -eq $a) { return }
    $rtb = $a["Rtb$which"]; $tb = $a["Count$which"]
    if ($null -eq $rtb -or $null -eq $tb -or $null -eq $rtb.Document) { return }
    $n = (Get-OArtPlain $rtb).Length
    $tb.Text = "Znakova: $n" + $(if ($a["${which}Dirty"]) { '    |    izmijenjeno' } else { '' })
    if ($a["Preview$which"].IsChecked -eq $true) { $a["Plain$which"].Text = Convert-OFlowToText $rtb.Document }
}

# ---- polja po zelji ----
function Set-OArtFields($r) {
    $a = $state.Art
    $p = $a.ArtFieldsPanel
    if ($a.FieldBoxes.Count -eq 0) {
        foreach ($f in $ArtFieldDefs) {
            $g = New-Object System.Windows.Controls.Grid
            $g.Margin = New-Object System.Windows.Thickness(0, 0, 0, 10)
            foreach ($wdt in @(190, -1, 40)) {
                $cd = New-Object System.Windows.Controls.ColumnDefinition
                $cd.Width = $(if ($wdt -lt 0) { New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) } else { New-Object System.Windows.GridLength($wdt) })
                [void]$g.ColumnDefinitions.Add($cd)
            }
            $l = New-Object System.Windows.Controls.TextBlock
            $l.Text = $f.Label; $l.VerticalAlignment = 'Center'; $l.ToolTip = "tHE_SetItem.$($f.Col)"
            $l.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
            $tb = New-Object System.Windows.Controls.TextBox
            $tb.MaxLength = 255
            [System.Windows.Controls.Grid]::SetColumn($tb, 1)
            $b = New-Object System.Windows.Controls.Button
            $b.Style = $a.Win.FindResource('IconButton'); $b.Content = [string][char]0xE70D; $b.Tag = $f.Col
            $b.ToolTip = 'Postojeće vrijednosti kod drugih artikala'
            $b.Width = 34; $b.Height = 34; $b.HorizontalAlignment = 'Right'
            [System.Windows.Controls.Grid]::SetColumn($b, 2)
            [void]$g.Children.Add($l); [void]$g.Children.Add($tb); [void]$g.Children.Add($b)
            [void]$p.Children.Add($g)
            Add-OClearButton $tb $a.Win
            $a.FieldBoxes[$f.Col] = $tb
            $tb.Add_TextChanged({ Update-OArtDirtyUi })
            $b.Add_Click({ param($s, $e) Open-OArtVals ([string]$s.Tag) })
        }
    }
    foreach ($f in $ArtFieldDefs) {
        $v = $r[$f.Col]
        $val = $(if ($v -is [System.DBNull] -or $null -eq $v) { '' } else { [string]$v })
        $a.FieldOrig[$f.Col] = $val
        $a.FieldBoxes[$f.Col].Text = $val
    }
}
function Open-OArtVals([string]$col) {
    $a = $state.Art
    $tb = $a.FieldBoxes[$col]
    if ($null -eq $tb) { return }
    if (-not $a.ValsCache.ContainsKey($col)) {
        try {
            Invoke-OSql $a.Conn $sqlOpFieldVals.Replace('__COL__', $col) @{} 'table' 60
            $a.ValsCache[$col] = $state.ORes.Tables[0]
        } catch { Set-Msg $a.ArtStatus ('Vrijednosti se ne mogu učitati: ' + $_.Exception.Message) 'err'; return }
    }
    $a.ValsTarget = $tb
    $a.ValsListA.ItemsSource = $a.ValsCache[$col].DefaultView
    $a.ValsSearchA.Text = ''
    Set-OArtValsFilter
    $a.PopValsA.PlacementTarget = $tb
    $a.PopValsA.Width = [Math]::Max(300, $tb.ActualWidth)
    $a.PopValsA.IsOpen = $true
    Invoke-Later $a.Win { [void]$state.Art.ValsSearchA.Focus() }
}
function Set-OArtValsFilter {
    $a = $state.Art
    $v = $a.ValsListA.ItemsSource
    if ($v -isnot [System.Data.DataView]) { return }
    $t = $a.ValsSearchA.Text.Trim()
    Set-CerRowFilter $v $(if ($t) { Get-RowLike 'V' $t } else { '' })
    $a.ValsInfoA.Text = "Vrijednosti: $($v.Count)" + $(if ($v.Table.Rows.Count -ge 3000) { ' (prvih 3000)' } else { '' })
}
function Complete-OArtVals {
    $a = $state.Art
    $it = $a.ValsListA.SelectedItem
    if ($it -isnot [System.Data.DataRowView] -or $null -eq $a.ValsTarget) { return }
    $a.ValsTarget.Text = [string]$it['V']
    $a.PopValsA.IsOpen = $false
    [void]$a.ValsTarget.Focus()
}

# ---- atributi ----
function Set-OArtAttrs($dt) {
    $a = $state.Art
    $a.ArtAttrPanel.Children.Clear()
    $a.AttrRows.Clear()
    foreach ($r in $dt.Rows) {
        $g = New-Object System.Windows.Controls.Grid
        $g.Margin = New-Object System.Windows.Thickness(0, 4, 0, 4)
        foreach ($wdt in @(230, -1)) {
            $cd = New-Object System.Windows.Controls.ColumnDefinition
            $cd.Width = $(if ($wdt -lt 0) { New-Object System.Windows.GridLength(1, [System.Windows.GridUnitType]::Star) } else { New-Object System.Windows.GridLength($wdt) })
            [void]$g.ColumnDefinitions.Add($cd)
        }
        $l = New-Object System.Windows.Controls.TextBlock
        $l.Text = ([string]$r['Naziv']).Trim(); $l.VerticalAlignment = 'Center'; $l.TextTrimming = 'CharacterEllipsis'
        $note = ([string]$r['Napomena']).Trim()
        if ($note) { $l.ToolTip = $note }
        $tb = New-Object System.Windows.Controls.TextBox
        $tb.Text = [string]$r['Vrijednost']
        [System.Windows.Controls.Grid]::SetColumn($tb, 1)
        [void]$g.Children.Add($l); [void]$g.Children.Add($tb)
        [void]$a.ArtAttrPanel.Children.Add($g)
        Add-OClearButton $tb $a.Win
        [void]$a.AttrRows.Add(@{ Id = [int]$r['Id']; Name = $l.Text; Orig = [string]$r['Vrijednost']; Box = $tb; Row = $g })
        $tb.Add_TextChanged({ Update-OArtDirtyUi })
    }
    Update-OArtAttrFilter
}
function Update-OArtAttrFilter {
    $a = $state.Art
    $t = $a.ArtAttrSearch.Text.Trim().ToLower()
    $only = ($a.ArtAttrFilled.IsChecked -eq $true)
    $shown = 0; $filled = 0
    foreach ($x in $a.AttrRows) {
        $has = [bool]$x.Box.Text.Trim()
        if ($has) { $filled++ }
        $vis = ((-not $t) -or $x.Name.ToLower().Contains($t)) -and ((-not $only) -or $has)
        Show-Visible $x.Row $vis
        if ($vis) { $shown++ }
    }
    $a.ArtAttrInfo.Text = "Prikazano: $shown od $($a.AttrRows.Count)    |    popunjeno: $filled"
}

# ---- slika ----
function Get-OImageExt($b) {
    if ($null -eq $b -or $b.Length -lt 4) { return 'bin' }
    if ($b[0] -eq 0xFF -and $b[1] -eq 0xD8) { return 'jpg' }
    if ($b[0] -eq 0x89 -and $b[1] -eq 0x50) { return 'png' }
    if ($b[0] -eq 0x47 -and $b[1] -eq 0x49) { return 'gif' }
    if ($b[0] -eq 0x42 -and $b[1] -eq 0x4D) { return 'bmp' }
    # 3.52.0: i WEBP, TIFF, ICO, HEIC / AVIF, SVG (do sad 'bin')
    if ($b.Length -ge 12 -and $b[0] -eq 0x52 -and $b[1] -eq 0x49 -and $b[2] -eq 0x46 -and $b[3] -eq 0x46 -and $b[8] -eq 0x57 -and $b[9] -eq 0x45 -and $b[10] -eq 0x42 -and $b[11] -eq 0x50) { return 'webp' }
    if (($b[0] -eq 0x49 -and $b[1] -eq 0x49 -and $b[2] -eq 0x2A -and $b[3] -eq 0x00) -or ($b[0] -eq 0x4D -and $b[1] -eq 0x4D -and $b[2] -eq 0x00 -and $b[3] -eq 0x2A)) { return 'tif' }
    if ($b[0] -eq 0x00 -and $b[1] -eq 0x00 -and $b[2] -eq 0x01 -and $b[3] -eq 0x00) { return 'ico' }
    if ($b.Length -ge 12 -and $b[4] -eq 0x66 -and $b[5] -eq 0x74 -and $b[6] -eq 0x79 -and $b[7] -eq 0x70) {
        $brand = [System.Text.Encoding]::ASCII.GetString($b, 8, 4)
        if ($brand -in @('avif', 'avis')) { return 'avif' }
        if ($brand -in @('heic', 'heix', 'heim', 'heis', 'hevc', 'hevx', 'mif1', 'msf1')) { return 'heic' }
    }
    $head = [System.Text.Encoding]::UTF8.GetString($b, 0, [Math]::Min(512, $b.Length))
    if ($head -match '^﻿?\s*<(\?xml|svg|!DOCTYPE svg)' -and $head -match '<svg') { return 'svg' }
    return 'bin'
}
function New-OBitmap([byte[]]$bytes, [int]$decodeWidth = 0) {
    $bi = New-Object System.Windows.Media.Imaging.BitmapImage
    $bi.BeginInit()
    $bi.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
    $bi.StreamSource = New-Object System.IO.MemoryStream(, $bytes)
    if ($decodeWidth -gt 0) { $bi.DecodePixelWidth = $decodeWidth }
    $bi.EndInit()
    $bi.Freeze()
    return $bi
}
function Set-OArtPicture($bytes) {
    $a = $state.Art
    if ($null -eq $bytes) {
        $a.ArtPicture.Source = $null; $a.ArtThumb.Source = $null
        Show-Visible $a.ArtPicEmpty $true
        $a.ArtPicInfo.Text = $(if ($a.PicChanged) { 'Slika će biti uklonjena na Sačuvaj izmjene.' } else { 'Artikal nema sliku.' })
        return
    }
    try {
        $bi = New-OBitmap $bytes
        $a.ArtPicture.Source = $bi
        $a.ArtThumb.Source = $bi
        Show-Visible $a.ArtPicEmpty $false
        $kb = [Math]::Round($bytes.Length / 1KB)
        $okDim = ((Get-OImageExt $bytes) -eq 'jpg' -and $bi.PixelWidth -eq $PicSize -and $bi.PixelHeight -eq $PicSize)
        $a.ArtPicInfo.Text = "$((Get-OImageExt $bytes).ToUpper())    ·    $($bi.PixelWidth) × $($bi.PixelHeight) px    ·    $kb KB" +
                             $(if (-not $okDim) { "`nNije JPG $PicSize × $PicSize px - dugme Prilagodi postojeću sliku." } else { '' }) +
                             $(if ($a.PicChanged) { "`nNova slika - upisuje se na Sačuvaj izmjene." } else { '' })
    } catch {
        $a.ArtPicture.Source = $null; $a.ArtThumb.Source = $null
        Show-Visible $a.ArtPicEmpty $true
        $a.ArtPicInfo.Text = "Slika ($([Math]::Round($bytes.Length / 1KB)) KB) nije u formatu koji se može prikazati."
    }
}
# Smanjenje velike slike: najvise $max px po duzoj strani; PNG ostaje PNG, ostalo JPEG (kvalitet 88)
# Kao EksportSlika: kvadrat $size x $size, proporcije se cuvaju, nista se ne sijece, visak bijelo; JPG bez EXIF.
# Original ostaje ako je vec JPG tacnih dimenzija i manji od optimizovanog. EXIF orijentacija (telefon) se uvazava.
function Convert-OImageSquare([byte[]]$bytes, [int]$size, [int]$quality, [bool]$upscale) {
    return , (Convert-OImageFit $bytes $size $size $quality $upscale)
}
function Convert-OImageFit([byte[]]$bytes, [int]$tw, [int]$th, [int]$quality, [bool]$upscale) {
    $ext = Get-OImageExt $bytes
    $src = [System.Windows.Media.Imaging.BitmapSource](New-OBitmap $bytes)
    if ($ext -eq 'jpg') {
        try {
            $fr = [System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.IO.MemoryStream(, $bytes)),
                    [System.Windows.Media.Imaging.BitmapCreateOptions]::DelayCreation, [System.Windows.Media.Imaging.BitmapCacheOption]::None)
            $o = $null
            if ($fr.Metadata -is [System.Windows.Media.Imaging.BitmapMetadata]) { $o = $fr.Metadata.GetQuery('/app1/ifd/{ushort=274}') }
            $angle = switch ([int]$o) { 3 { 180 } 6 { 90 } 8 { 270 } default { 0 } }
            if ($angle -ne 0) {
                $src = New-Object System.Windows.Media.Imaging.TransformedBitmap($src, (New-Object System.Windows.Media.RotateTransform($angle)))
            }
        } catch { }
    }
    $w = $src.PixelWidth; $h = $src.PixelHeight
    $scale = [Math]::Min($tw / [double]$w, $th / [double]$h)
    if (-not $upscale -and $scale -gt 1) { $scale = 1.0 }
    $dw = [Math]::Max(1, [Math]::Round($w * $scale)); $dh = [Math]::Max(1, [Math]::Round($h * $scale))
    $x = [Math]::Floor(($tw - $dw) / 2); $y = [Math]::Floor(($th - $dh) / 2)
    $dv = New-Object System.Windows.Media.DrawingVisual
    [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($dv, [System.Windows.Media.BitmapScalingMode]::HighQuality)
    $dc = $dv.RenderOpen()
    $dc.DrawRectangle([System.Windows.Media.Brushes]::White, $null, (New-Object System.Windows.Rect(0, 0, $tw, $th)))
    $dc.DrawImage($src, (New-Object System.Windows.Rect($x, $y, $dw, $dh)))
    $dc.Close()
    $rt = New-Object System.Windows.Media.Imaging.RenderTargetBitmap($tw, $th, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $rt.Render($dv)
    $enc = New-Object System.Windows.Media.Imaging.JpegBitmapEncoder
    $enc.QualityLevel = $quality
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create((New-Object System.Windows.Media.Imaging.FormatConvertedBitmap($rt, [System.Windows.Media.PixelFormats]::Bgr24, $null, 0))))
    $ms = New-Object System.IO.MemoryStream
    $enc.Save($ms)
    $out = $ms.ToArray()
    if ($ext -eq 'jpg' -and $w -eq $tw -and $h -eq $th -and $bytes.Length -le $out.Length) { return , $bytes }
    return , $out
}
function Optimize-OArtPicture {
    $a = $state.Art
    if ($null -eq $a.PicBytes) { Set-Msg $a.ArtStatus 'Artikal nema sliku.' 'err'; return }
    try {
        $new = Convert-OImageSquare $a.PicBytes $PicSize $PicQuality ($a.ArtPicUpscale.IsChecked -eq $true)
        if ([object]::ReferenceEquals($new, $a.PicBytes)) {        # vec je JPG tacnih dimenzija (original ostaje)
            Set-Msg $a.ArtStatus "Slika je već JPG $PicSize × $PicSize px - ništa za promjenu." 'muted'; return
        }
        $old = $a.PicBytes.Length
        $a.PicBytes = $new
        $a.PicChanged = $true
        Set-OArtPicture $a.PicBytes
        Set-Msg $a.ArtStatus "Slika prilagođena na $PicSize × $PicSize px: $([Math]::Round($old / 1KB)) KB -> $([Math]::Round($new.Length / 1KB)) KB. Upisuje se na Sačuvaj izmjene." 'muted'
        Update-OArtDirtyUi
    } catch { Set-Msg $a.ArtStatus ('Slika se ne može prilagoditi: ' + $_.Exception.Message) 'err' }
}
function Import-OArtPicture {
    $a = $state.Art
    $dlg = New-Object Microsoft.Win32.OpenFileDialog
    $dlg.Title = 'Izaberi sliku artikla'
    $dlg.Filter = 'Slike (*.jpg;*.jpeg;*.png;*.bmp;*.gif)|*.jpg;*.jpeg;*.png;*.bmp;*.gif|Svi fajlovi (*.*)|*.*'
    if ($dlg.ShowDialog($a.Win) -ne $true) { return }
    try {
        $bytes = [System.IO.File]::ReadAllBytes($dlg.FileName)
        [void](New-OBitmap $bytes)            # provjera da je slika
        $orig = $bytes.Length
        if ($a.ArtPicFit.IsChecked -eq $true) { $bytes = Convert-OImageSquare $bytes $PicSize $PicQuality ($a.ArtPicUpscale.IsChecked -eq $true) }
        $a.PicBytes = $bytes
        $a.PicChanged = $true
        Set-OArtPicture $a.PicBytes
        Set-Msg $a.ArtStatus $(if ($a.ArtPicFit.IsChecked -eq $true) { "Slika prilagođena na $PicSize × $PicSize px JPG ($([Math]::Round($orig / 1KB)) KB -> $([Math]::Round($bytes.Length / 1KB)) KB). Upisuje se na Sačuvaj izmjene." } else { 'Nova slika se upisuje na Sačuvaj izmjene.' }) 'muted'
        Update-OArtDirtyUi
    } catch { Set-Msg $a.ArtStatus ('Slika se ne može učitati: ' + $_.Exception.Message) 'err' }
}
function Export-OArtPicture {
    $a = $state.Art
    if ($null -eq $a.PicBytes) { Set-Msg $a.ArtStatus 'Artikal nema sliku.' 'err'; return }
    $ext = Get-OImageExt $a.PicBytes
    $dlg = New-Object Microsoft.Win32.SaveFileDialog
    $dlg.Title = 'Sačuvaj sliku artikla'
    $dlg.FileName = (($a.Ident -replace '[\\/:\*\?"<>\|]', '_') + ".$ext")
    $dlg.Filter = "Slika (*.$ext)|*.$ext|Svi fajlovi (*.*)|*.*"
    if ($dlg.ShowDialog($a.Win) -ne $true) { return }
    try { [System.IO.File]::WriteAllBytes($dlg.FileName, $a.PicBytes); Set-Msg $a.ArtStatus "Slika sačuvana: $($dlg.FileName)" 'ok' }
    catch { Set-Msg $a.ArtStatus ('Slika nije sačuvana: ' + $_.Exception.Message) 'err' }
}

# ---- izmjene i cuvanje ----
function Get-OArtChanges {
    $a = $state.Art
    $list = New-Object System.Collections.ArrayList
    if ($null -eq $a -or $null -eq $a.Row -or $a.Loading) { return , $list }
    $short = { param($s) $s = [string]$s; $s = $s -replace '\s+', ' '; if ($s.Length -gt 50) { $s.Substring(0, 50) + '...' } elseif ($s) { $s } else { '(prazno)' } }
    $nm = $a.ArtName.Text.Trim()
    if ($nm -cne $a.OrigName) { [void]$list.Add(@{ Kind = 'name'; New = $nm; Text = "Naziv: $(& $short $a.OrigName)  ->  $(& $short $nm)" }) }
    if ($a.DescrDirty) { [void]$list.Add(@{ Kind = 'descr'; Text = "Opis izmijenjen ($((Get-OArtPlain $a.RtbDescr).Length) znakova)" }) }
    elseif ($a.DescrHasRtf) { [void]$list.Add(@{ Kind = 'descrrtf'; Text = 'Opis: uklanja se RTF zapis (sajt ga prikazuje kao kodiran tekst), tekst ostaje' }) }
    if ($a.TechDirty)  { [void]$list.Add(@{ Kind = 'tech';  Text = "Tehnološki postupak izmijenjen ($((Get-OArtPlain $a.RtbTech).Length) znakova)" }) }
    elseif ($a.TechHasRtf) { [void]$list.Add(@{ Kind = 'techrtf'; Text = 'Tehnološki postupak: uklanja se RTF zapis, tekst ostaje' }) }
    foreach ($f in $ArtFieldDefs) {
        $tb = $a.FieldBoxes[$f.Col]
        if ($null -eq $tb) { continue }
        $nv = $tb.Text
        if ($nv -cne [string]$a.FieldOrig[$f.Col]) {
            [void]$list.Add(@{ Kind = 'field'; Col = $f.Col; New = $nv; Text = "$($f.Label): $(& $short $a.FieldOrig[$f.Col])  ->  $(& $short $nv)" })
        }
    }
    foreach ($x in $a.AttrRows) {
        if ($x.Box.Text -cne $x.Orig) { [void]$list.Add(@{ Kind = 'attr'; AttrId = $x.Id; New = $x.Box.Text; Text = "Atribut $($x.Name): $(& $short $x.Orig)  ->  $(& $short $x.Box.Text)" }) }
    }
    if ($a.PicChanged) {
        [void]$list.Add(@{ Kind = 'pic'; Text = $(if ($null -eq $a.PicBytes) { 'Slika: uklanja se' } else { "Slika: nova ($([Math]::Round($a.PicBytes.Length / 1KB)) KB)" }) })
    }
    return , $list
}
function Update-OArtDirtyUi {
    $a = $state.Art
    if ($null -eq $a -or $a.Loading) { return }
    $n = (Get-OArtChanges).Count
    $a.ArtSave.IsEnabled = ($n -gt 0)
    if ($n -gt 0) { Set-Msg $a.ArtStatus "Nesačuvanih izmjena: $n" 'muted' }
    elseif (-not $a.ArtStatus.Text -or $a.ArtStatus.Text -like 'Nesačuvanih*') { Set-Msg $a.ArtStatus '' 'muted' }
}

function Invoke-OArtSave {
    $a = $state.Art
    if ($null -eq $a) { return }
    $ch = Get-OArtChanges
    if ($ch.Count -eq 0) { Set-Msg $a.ArtStatus 'Nema izmjena za čuvanje.' 'muted'; return }
    if (@($ch | Where-Object { $_.Kind -eq 'name' -and -not $_.New }).Count -gt 0) { Set-Msg $a.ArtStatus 'Naziv ne smije biti prazan.' 'err'; return }
    $msg = "Sačuvati izmjene artikla $($a.Ident) $(Get-OWhere $a.Conn)?`r`n`r`n" + (($ch | ForEach-Object { $_.Text }) -join "`r`n")
    if (-not (Show-Confirm $a.Win 'Artikal - izmjene' $msg 'Sačuvaj' $false)) { return }

    $sets = New-Object System.Collections.ArrayList
    $prm  = @{ '@id' = (New-OVarchar $a.Ident 16) }
    $attrSql = New-Object System.Text.StringBuilder
    $i = 0
    foreach ($c in $ch) {
        switch ($c.Kind) {
            'name'  { [void]$sets.Add('acName = @name'); $prm['@name'] = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 80; Value = [string]$c.New } }
            # opis / tehnoloski postupak: samo obican tekst (kao TXT u Pantheonu); RTF zapis se brise
            'descr'    { [void]$sets.Add('acDescr = @descr'); [void]$sets.Add('acDescrRTF = NULL')
                         $prm['@descr'] = @{ Type = [System.Data.SqlDbType]::VarChar; Size = -1; Value = [string](Get-OArtPlain $a.RtbDescr) } }
            'descrrtf' { [void]$sets.Add('acDescrRTF = NULL') }
            'tech'     { [void]$sets.Add('acTechProcedure = @tech'); [void]$sets.Add('acTechProcedureRTF = NULL')
                         $prm['@tech'] = @{ Type = [System.Data.SqlDbType]::VarChar; Size = -1; Value = [string](Get-OArtPlain $a.RtbTech) } }
            'techrtf'  { [void]$sets.Add('acTechProcedureRTF = NULL') }
            'field' {
                if ($c.Col -notmatch '^acFieldS[A-J]$') { continue }
                [void]$sets.Add("$($c.Col) = @$($c.Col)")
                $prm["@$($c.Col)"] = @{ Type = [System.Data.SqlDbType]::VarChar; Size = 255; Value = [string]$c.New }
            }
            'pic'   {
                [void]$sets.Add('acPicture = @pic')
                $picPrm = @{ Type = [System.Data.SqlDbType]::VarBinary; Size = -1; Value = $null }
                if ($null -ne $a.PicBytes) { $picPrm.Value = $a.PicBytes }
                $prm['@pic'] = $picPrm
            }
            'attr'  {
                $i++
                $pa = "@a$i"; $pv = "@a${i}v"
                $prm[$pa] = [int]$c.AttrId
                $prm[$pv] = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = -1; Value = [string]$c.New }
                # 3.45.0: Brend - acType uvijek 1 (inace se ne vidi u Pantheonu i na webshopu); ostali atributi zadrzavaju svoj acType
                [void]$attrSql.AppendLine("UPDATE dbo._atributi_identi SET acValue = $pv, acType = CASE WHEN EXISTS (SELECT 1 FROM dbo._atributi_sifarnik s WHERE s.anQid = $pa AND s.acName = 'Brend') THEN '1' ELSE acType END WHERE acIdent = @id AND anQidAtributa = $pa;")
                [void]$attrSql.AppendLine("IF @@ROWCOUNT = 0 AND $pv <> N'' INSERT INTO dbo._atributi_identi (acIdent, acType, anQidAtributa, acValue) VALUES (@id, 1, $pa, $pv);")
            }
        }
    }
    $sql = "SET NOCOUNT ON;`n"
    if ($sets.Count -gt 0) {
        [void]$sets.Add('adTimeChg = GETDATE()'); [void]$sets.Add("anUserChg = ISNULL($CerUidSql, anUserChg)")   # 3.49.0: ko je i kada mijenjao (Log izmjena)
        $sql += 'UPDATE dbo.tHE_SetItem SET ' + ($sets -join ', ') + " WHERE acIdent = @id;`n"
    }
    $sql += $attrSql.ToString() + 'SELECT 1 AS Ok;'
    Set-Busy $a.Win $true
    try {
        Invoke-OSql $a.Conn $sql $prm 'scalar' 120
        Write-AuditLog ("OPER    [$($a.Conn.Server) / $($a.Conn.Database)]  Artikal $($a.Ident): " + (($ch | ForEach-Object { $_.Text }) -join ' ; '))
        $a.Changed = $true
        Set-Busy $a.Win $false
        Update-OArtModal
        Set-Msg $a.ArtStatus "Sačuvano ($($ch.Count) izmjena)." 'ok'
    }
    catch {
        Write-AuditLog "OPER    [$($a.Conn.Server) / $($a.Conn.Database)]  Artikal $($a.Ident): izmjene NEUSPJELE: $($_.Exception.Message)"
        Set-Msg $a.ArtStatus ('Greška, izmjene nisu upisane: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $a.Win $false }
}

# Poslije izmjene u prozoru: osvjezi samo taj red u tabeli Artikli (bez ponovne pretrage svih artikala)
function Update-OArtRow([string]$ident) {
    $v = $oaGrid.ItemsSource
    if ($v -isnot [System.Data.DataView] -or $null -eq $state.OAConn) { return }
    $extra = ''
    foreach ($c in $ArtCols) {
        if ($c.Big -and $state.OACols[$c.Path].Visibility -eq [System.Windows.Visibility]::Visible) { $extra += ",`n    $($c.Sql) AS $($c.Path)" }
    }
    try {
        $prm = @{ '@q' = (New-OVarchar $null 10); '@ncl' = 0; '@cle' = (New-OXmlParam @()); '@clp' = (New-OXmlParam @())
                  '@pr' = (New-OVarchar $null 10); '@br' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 10; Value = $null }
                  '@skl' = (New-OXmlParam $StockWarehouses); '@web' = 0; '@akt' = 0; '@zal' = 0; '@zak' = 0
                  '@sklz' = (New-OXmlParam (Get-OArtStockWh).List); '@zsve' = [int](Get-OArtStockWh).All
                  '@nids' = 1; '@ids' = (New-OXmlParam @($ident)); '@idpat' = (New-OXmlParam @()) }
        Invoke-OSql $state.OAConn $sqlOpArtFind.Replace('__EXTRA__', $extra) $prm 'table' 60
        $nr = $state.ORes.Tables[0]
        if ($nr.Rows.Count -eq 0) { return }
        $src = $nr.Rows[0]
        foreach ($row in $v.Table.Select("Ident = '$($ident.Replace("'", "''"))'")) {
            foreach ($col in $nr.Columns) {
                if ($col.ColumnName -eq 'Oznaci' -or -not $v.Table.Columns.Contains($col.ColumnName)) { continue }
                if ($v.Table.Columns[$col.ColumnName].ReadOnly) { $v.Table.Columns[$col.ColumnName].ReadOnly = $false }
                $row[$col.ColumnName] = $src[$col.ColumnName]
            }
        }
        # 3.64.0: kolone atributa tog artikla
        if ((Get-OArtAttrShown).Count -gt 0) {
            $tmp = New-Object System.Data.DataTable; [void]$tmp.Columns.Add('Ident', [string]); [void]$tmp.Rows.Add($ident)
            if (-not (Add-OArtAttrValues $state.OAConn $tmp)) {
                foreach ($row in $v.Table.Select("Ident = '$($ident.Replace("'", "''"))'")) {
                    foreach ($tc in $tmp.Columns) { if ($tc.ColumnName -like 'Atr_*' -and $v.Table.Columns.Contains($tc.ColumnName)) { $row[$tc.ColumnName] = $tmp.Rows[0][$tc.ColumnName] } }
                }
            }
        }
        Update-APicRows $oaGrid                          # nova slika artikla: slicica se ucita ponovo (kljuc = velicina slike)
        Set-Msg $oaStatus "Artikal $ident je izmijenjen i osvježen u tabeli." 'muted'
    } catch { Set-Msg $oaStatus ('Artikal je sačuvan, ali red u tabeli se ne može osvježiti: ' + $_.Exception.Message) 'err' }
}

$repRuleXaml = Get-CerText 'xaml\repRule.xaml'

$repSetXaml = Get-CerText 'xaml\repSet.xaml'

$repTypeXaml = Get-CerText 'xaml\repType.xaml'
