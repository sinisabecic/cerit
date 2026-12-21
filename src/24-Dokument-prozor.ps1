
# ---------- Prozor dokumenta: otvaranje, stavke, nosilac troska, kupac ----------
# $conn / $owner: kad se otvara iz drugog prozora (Sifarnici - aktivnost korisnika); tada se spisak u Operacijama ne osvjezava.
# Da li je dokument promijenjen (nosilac, kupac): $state.DocLastChanged.
function Show-ODocument([string]$kind, [string]$key, $conn = $null, $owner = $null) {       # kind: D = racun (tHE_Move), O = narudzbenica (tHE_Order)
    $ext = $null -ne $conn
    if (-not $ext) { $conn = if ($kind -eq 'D') { $state.ODConn } else { $state.OOConn } }
    $state.DocLastChanged = $false
    if ($null -eq $conn -or -not $key.Trim()) { return }
    $w = New-WpfWindow $docXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $(if ($null -ne $owner) { $owner } else { $oWin }))
    $d = @{ Win = $w; Kind = $kind; Key = $key.Trim(); Conn = $conn; Changed = $false; Hdr = $null; CdName = ''
            Title = $w.FindName('DocTitle'); Sub = $w.FindName('DocSub')
            Datum = $w.FindName('HdrDatum'); Clerk = $w.FindName('HdrClerk'); Lbl2 = $w.FindName('Lbl2'); V2 = $w.FindName('Hdr2')
            Iznos = $w.FindName('HdrIznos'); Lbl3 = $w.FindName('Lbl3'); V3 = $w.FindName('Hdr3'); Lbl4 = $w.FindName('Lbl4'); V4 = $w.FindName('Hdr4')
            Kupac = $w.FindName('HdrKupac'); KupacNaziv = $w.FindName('HdrKupacNaziv'); Cons = $w.FindName('ChkConsD'); BtnBuyer = $w.FindName('BtnBuyerD')
            LblPrim = $w.FindName('LblPrim'); RowPrim = $w.FindName('RowPrim'); Prim = $w.FindName('HdrPrim'); PrimNaziv = $w.FindName('HdrPrimNaziv')
            ItemsTitle = $w.FindName('ItemsTitleD'); Grid = $w.FindName('DocItems'); CountTb = $w.FindName('DocCount')
            NewCd = $w.FindName('DocNewCd'); PickCd = $w.FindName('DocPickCd'); SetCd = $w.FindName('DocSetCd'); Status = $w.FindName('DocStatus')
            Badge = $w.FindName('DocBadge'); LblIznos = $w.FindName('LblIznos'); LblKupac = $w.FindName('LblKupac'); ColsDone = $false; Niv = $false; Extra = ''
            Band = $w.FindName('DocBand'); BandGroups = $null; Scroll = $null; BandHandler = $null; ColsCC = $null
            StatusBadge = $w.FindName('DocStatusBadge'); StatusBadgeText = $w.FindName('DocStatusBadgeText')
            Pop = $false; IdentShown = $false; PopBadge = $w.FindName('DocPopBadge'); PopRow = $w.FindName('DocPopRow'); PopZap = $w.FindName('PopZap'); PopPop = $w.FindName('PopPop')
            PopMpc = $w.FindName('PopMpc'); PopPc = $w.FindName('PopPc'); PopUk = $w.FindName('PopUk'); PopInv = $w.FindName('PopInv'); PopNote = $w.FindName('PopNote')
            CdBar = $w.FindName('DocCdBar') }
    $state.Doc = $d
    if ($kind -eq 'D') {
        $d.Lbl2.Text = 'Datum fakture'; $d.Lbl3.Text = 'Objekat'; $d.Lbl4.Text = 'Stanje'
        Show-Visible $d.Cons $false; Show-Visible $d.LblPrim $false; Show-Visible $d.RowPrim $false
    } else {
        $d.Lbl2.Text = 'Skladište'; $d.Lbl3.Text = 'Status'; $d.Lbl4.Text = 'Završena'
        $d.Cons.ToolTip = 'Upiši istog kupca i kao primaoca (acConsignee).'
    }
    $d.BtnBuyer.ToolTip = 'Kupac se mijenja za cijeli dokument (zaglavlje).'
    Add-OClearButton $d.NewCd $w
    $d.SetCd.ToolTip = 'Nosilac troška se upisuje samo na označene stavke.'

    $d.Master = New-OCheckColumn $d.Grid $w        # ostale kolone: Add-ODocModalColumns poslije prvog ucitavanja

    $d.Grid.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $state.Doc.Grid $e) { Update-ODocModalCount } })
    $d.Master.Add_Click({ Set-OChecked $state.Doc.Grid ((Get-OCheckedCount $state.Doc.Grid) -ne (Get-ORowCount $state.Doc.Grid)); Update-ODocModalCount })
    $d.PickCd.Add_Click({ Select-ODocModalCd })
    $d.SetCd.Add_Click({ Invoke-ODocModalSetCd })
    $d.BtnBuyer.Add_Click({ Invoke-ODocModalSetBuyer })
    $w.FindName('DocPdf').Add_Click({ Show-PrnDialog })
    Set-CerExportButton $w $w.FindName('DocExcel') { $dd = $state.Doc; Invoke-ExportGrid $dd.Grid $dd.Title.Text $dd.Status $dd.Win $dd.Conn } { $dd = $state.Doc; Export-GridPdf $dd.Grid $dd.Title.Text $dd.Status $dd.Win }
    # desni klik na stavku (3.40.0): artikal, nosilac troska, izvoz (+ zajednicke radnje)
    Register-CerGridCtx $d.Grid @{
        Items = @(
            @{ T = 'Otvori artikal'; K = 'Dvoklik'; Show = { param($c) Test-CerCtxCol $c 'Ident' }
               Run = { param($c) $dd = $state.Doc; Show-OArticle ([string]$c.Item['Ident']).Trim() 'D' $dd.Conn $dd.Win; if ($state.ArtLastChanged) { Update-ODocModal } } },
            $CtxCopyIdent, '-',
            @{ Btn = $d.SetCd; T = 'Postavi nosioca troška označenim stavkama' },
            @{ Btn = $w.FindName('DocPdf'); T = 'PDF, pregled i štampa'; K = 'Ctrl+P' }
        )
        Count = { Update-ODocModalCount }; ExportBtn = $w.FindName('DocExcel')
    }
    # dvoklik na stavku: prozor artikla (isti kao u Artiklima), nad bazom dokumenta
    $d.Grid.Add_MouseDoubleClick({
        param($s, $e)
        $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
        if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
        $id = ([string]$row.Item['Ident']).Trim()
        if (-not $id) { return }
        $e.Handled = $true
        $state.ArtOpenDoc = $id
        Invoke-Later $state.Doc.Win { $dd = $state.Doc; Show-OArticle $state.ArtOpenDoc 'D' $dd.Conn $dd.Win; if ($state.ArtLastChanged) { Update-ODocModal } }
    })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        if ($e.Key -eq 'P' -and ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control) -and
            $state.Doc.Win.FindName('DocPdf').Visibility -eq 'Visible') { $e.Handled = $true; Show-PrnDialog; return }
        if (Invoke-ODocModalShortcut $e) { $e.Handled = $true }
    })
    $w.Add_ContentRendered({ Update-ODocModal; [void]$state.Doc.Grid.Focus() })

    [void]$w.ShowDialog()
    if ($d.BandHandler) { $d.Grid.remove_LayoutUpdated($d.BandHandler) }      # LayoutUpdated je globalan - skinuti ga
    $changed = $d.Changed
    $state.Doc = $null
    $state.DocLastChanged = [bool]$changed
    if ($changed -and -not $ext) { if ($kind -eq 'D') { Update-ODoc } else { Update-OOrd } }     # osvjezi spisak (kupac, nosioci, bez NT)
}

function Update-ODocModalCount {
    $d = $state.Doc
    Update-OCount $d.Grid $d.Master $d.CountTb 'stavki' $d.Extra
}

# Kolone stavki: obican dokument / narudzbenica / nivelacija (kao u Pantheonu: Prodajna sa PDV i bez PDV)
function Add-ODocModalColumns([bool]$niv, [bool]$pop = $false) {
    $d = $state.Doc
    if ($pop) {
        # popis (inventar): kao u Pantheonu
        $cols = @(
            @{ Path = 'RedBr';      Head = 'Poz.';                   W = 0.35; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
            @{ Path = 'Ident';      Head = 'Ident';                  W = 0.65; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
            @{ Path = 'Naziv';      Head = 'Naziv';                  W = 2.6;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
            @{ Path = 'JM';         Head = 'JM';                     W = 0.35; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
            @{ Path = 'Inventar';   Head = 'Inventar';               W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N3' },
            @{ Path = 'Stanje';     Head = 'Stanje';                 W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N3' },
            @{ Path = 'Razlika';    Head = 'Razlika';                W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N3' },
            @{ Path = 'CijenaVrij'; Head = "Cijena za`nvrijed.";     W = 0.65; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'ProdajnaC';  Head = "Prodajna`ncijena";       W = 0.65; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'MPC';        Head = 'MP cijena';              W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'VrijSkl';    Head = "Vrijednost`nskladišta";  W = 0.7;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'Rezerv';     Head = "Rezervisana`nkoličina";  W = 0.7;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N3' },
            @{ Path = 'Slobodne';   Head = "Slobodne`nzalihe";       W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N3' }
        )
    }
    elseif ($niv) {
        $cols = @(
            @{ Path = 'RedBr';         Head = 'Poz.';         W = 0.35; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
            @{ Path = 'Ident';         Head = 'Ident';        W = 0.7;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
            @{ Path = 'Naziv';         Head = 'Naziv';        W = 2.2;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
            @{ Path = 'Kolicina';      Head = 'Zaliha';       W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N3' },
            @{ Path = 'JM';            Head = 'JM';           W = 0.35; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
            @{ Path = 'Odjeljenje';    Head = 'Odjeljenje';   W = 0.7;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
            @{ Path = 'Nosilac';       Head = 'Nosilac tr.';  W = 0.7;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
            @{ Path = 'StaraSaPDV';    Head = 'Stara cijena'; W = 0.75; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'NovaSaPDV';     Head = 'Nova cijena';  W = 0.75; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'RazlikaSaPDV';  Head = 'Razlika';      W = 0.7;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'ProcSaPDV';     Head = '%';            W = 0.5;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
            @{ Path = 'MarzaSaPDV';    Head = 'Marža';        W = 0.5;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
            @{ Path = 'StaraBezPDV';   Head = 'Stara cijena'; W = 0.75; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'NovaBezPDV';    Head = 'Nova cijena';  W = 0.75; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'RazlikaBezPDV'; Head = 'Razlika';      W = 0.7;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N4' },
            @{ Path = 'ProcBezPDV';    Head = '%';            W = 0.5;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
            @{ Path = 'MarzaBezPDV';   Head = 'Marža';        W = 0.5;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' }
        )
    } else {
        $cols = @(
            @{ Path = 'RedBr';        Head = 'Rb.';            W = 0.4; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
            @{ Path = 'Ident';        Head = 'Ident';          W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
            @{ Path = 'Naziv';        Head = 'Naziv';          W = 3.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
            @{ Path = 'Kolicina';     Head = 'Količina';       W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
            @{ Path = 'JM';           Head = 'JM';             W = 0.4; Cell = 'CellCenter'; Hdr = 'HdrCenter' }
        )
        if ($d.Kind -eq 'O') { $cols += @{ Path = 'Cijena'; Head = 'Cijena'; W = 0.8; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N2' } }
        $cols += @{ Path = 'Nosilac';      Head = 'Nosilac troška'; W = 1.0; Cell = 'CellLeft'; Hdr = 'HdrLeft' }
        $cols += @{ Path = 'NosilacNaziv'; Head = 'Naziv nosioca';  W = 1.8; Cell = 'CellLeft'; Hdr = 'HdrLeft' }
    }
    $byPath = @{}
    foreach ($c in $cols) {
        $col = New-TextColumn $c $d.Win
        [void]$d.Grid.Columns.Add($col)
        $byPath[$c.Path] = $col
    }
    if ($pop) {
        # siri prozor (vise kolona), centriran na ekranu na kome je prozor
        $wa = Get-WindowWorkArea $d.Win
        $nw = [Math]::Min(1700, $wa.Width - 40)
        if ($nw -gt $d.Win.Width) { $d.Win.Width = $nw; $d.Win.Left = $wa.Left + ($wa.Width - $nw) / 2 }
        $nh = [Math]::Min(1000, $wa.Height - 40)
        if ($nh -gt $d.Win.Height) { $d.Win.Height = $nh; $d.Win.Top = $wa.Top + ($wa.Height - $nh) / 2 }
    }
    if ($niv) {
        # grupe kolona iznad tabele (kao u Pantheonu)
        $d.BandGroups = New-Object System.Collections.ArrayList
        foreach ($g in @(@('Pozicija', $d.Grid.Columns[0], $byPath['Nosilac']),
                         @('Prodajna sa PDV', $byPath['StaraSaPDV'], $byPath['MarzaSaPDV']),
                         @('Prodajna bez PDV', $byPath['StaraBezPDV'], $byPath['MarzaBezPDV']))) {
            $b = New-Object System.Windows.Controls.Border
            $b.Height = 30
            $b.BorderThickness = New-Object System.Windows.Thickness(0, 0, 1, 1)
            $b.SetResourceReference([System.Windows.Controls.Border]::BorderBrushProperty, 'CardStrokeBrush')
            $tb = New-Object System.Windows.Controls.TextBlock
            $tb.Text = $g[0]; $tb.FontSize = 12; $tb.FontWeight = [System.Windows.FontWeights]::SemiBold
            $tb.HorizontalAlignment = 'Center'; $tb.VerticalAlignment = 'Center'
            $tb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
            $b.Child = $tb
            [void]$d.Band.Children.Add($b)
            $all = @($d.Grid.Columns); $i1 = [array]::IndexOf($all, $g[1]); $i2 = [array]::IndexOf($all, $g[2])
            [void]$d.BandGroups.Add(@{ Border = $b; Cols = @($all[$i1..$i2]) })          # grupa prati svoje vidljive kolone
        }
        Show-Visible $d.Band $true
        $d.BandHandler = [System.EventHandler]{ Update-ODocBand }
        $d.Grid.add_LayoutUpdated($d.BandHandler)
        # siri prozor za sve kolone cijena, centriran na ekranu na kome je prozor (ne na glavnom ekranu)
        $wa = Get-WindowWorkArea $d.Win
        $nw = [Math]::Min(1600, $wa.Width - 40)
        if ($nw -gt $d.Win.Width) {
            $d.Win.Width = $nw
            $d.Win.Left = $wa.Left + ($wa.Width - $nw) / 2
        }
    }
    # izbor kolona (dugme Kolone i desni klik na zaglavlje); pamti se posebno za nivelaciju, popis, dokument i narudzbenicu
    $ck = $(if ($niv) { 'Dokument.Nivelacija' } elseif ($pop) { 'Dokument.Popis' } elseif ($d.Kind -eq 'O') { 'Narudzbenica' } else { 'Dokument' })
    $lbl = @{}
    if ($niv) {
        foreach ($p in @('Stara cijena|Stara', 'Nova cijena|Nova', 'Razlika|Razlika', '%|Proc', 'Marža|Marza')) {
            $pp = $p.Split('|'); $lbl["$($pp[1])SaPDV"] = "$($pp[0]) (sa PDV)"; $lbl["$($pp[1])BezPDV"] = "$($pp[0]) (bez PDV)"
        }
    }
    $d.ColsCC = Enable-CerColumnChooser $d.Win $d.Grid $ck $d.Win.FindName('DocCols') $lbl @() $(if ($niv) { { Update-ODocBand } } else { $null })
    $d.ColsDone = $true
}

# Grupe kolona prate sirinu i horizontalni pomak kolona tabele
function Update-ODocBand {
    $d = $state.Doc
    if ($null -eq $d -or $null -eq $d.BandGroups) { return }
    if ($null -eq $d.Scroll) {
        try { $d.Scroll = $d.Grid.Template.FindName('DG_ScrollViewer', $d.Grid) } catch { }
    }
    $off = 0.0
    if ($null -ne $d.Scroll) { $off = $d.Scroll.HorizontalOffset }
    $x = 0.0
    $pos = @{}
    foreach ($c in @($d.Grid.Columns | Sort-Object DisplayIndex)) {
        if ($c.Visibility -ne [System.Windows.Visibility]::Visible) { continue }
        $pos[$c] = @($x, $c.ActualWidth)
        $x += $c.ActualWidth
    }
    foreach ($g in $d.BandGroups) {
        $vis = @($g.Cols | Where-Object { $pos.ContainsKey($_) })                    # vidljive kolone grupe (izbor kolona)
        if ($vis.Count -eq 0) { if ($g.Border.Visibility -ne 'Collapsed') { $g.Border.Visibility = 'Collapsed' }; continue }
        if ($g.Border.Visibility -ne 'Visible') { $g.Border.Visibility = 'Visible' }
        $x1 = ($vis | ForEach-Object { $pos[$_][0] } | Measure-Object -Minimum).Minimum
        $x2 = ($vis | ForEach-Object { $pos[$_][0] + $pos[$_][1] } | Measure-Object -Maximum).Maximum
        $left = $x1 - $off
        $w = [Math]::Max(0, $x2 - $x1)
        if ([System.Windows.Controls.Canvas]::GetLeft($g.Border) -ne $left) { [System.Windows.Controls.Canvas]::SetLeft($g.Border, $left) }
        if ($g.Border.Width -ne $w) { $g.Border.Width = $w }
    }
}

# Radna povrsina ekrana na kome je prozor (u WPF jedinicama) - za vise monitora
function Get-WindowWorkArea($win) {
    try {
        Add-Type -AssemblyName System.Windows.Forms
        $h = (New-Object System.Windows.Interop.WindowInteropHelper($win)).Handle
        $wa = [System.Windows.Forms.Screen]::FromHandle($h).WorkingArea
        $m = [System.Windows.PresentationSource]::FromVisual($win).CompositionTarget.TransformFromDevice
        $tl = $m.Transform((New-Object System.Windows.Point($wa.Left, $wa.Top)))
        $br = $m.Transform((New-Object System.Windows.Point($wa.Right, $wa.Bottom)))
        return @{ Left = $tl.X; Top = $tl.Y; Width = $br.X - $tl.X; Height = $br.Y - $tl.Y }
    } catch {
        $w = [System.Windows.SystemParameters]::WorkArea
        return @{ Left = $w.Left; Top = $w.Top; Width = $w.Width; Height = $w.Height }
    }
}

# Zaglavlje i stavke iz baze (poslije izmjene se citaju ponovo; oznake stavki ostaju)
function Update-ODocModal {
    $d = $state.Doc
    $keepIds = $null
    if ($d.Grid.ItemsSource -is [System.Data.DataView]) {
        $keepIds = @{}
        foreach ($r in (Get-OChecked $d.Grid)) { $keepIds["$($r['Id'])"] = $true }
    }
    Set-Busy $d.Win $true
    Flush-UI $d.Win
    try {
        $sql = if ($d.Kind -eq 'D') { $sqlOpDocOne } else { $sqlOpOrdOne }
        Invoke-OSql $d.Conn $sql @{ '@key' = @{ Type = [System.Data.SqlDbType]::Char; Size = 13; Value = [string]$d.Key } } 'table' 60
        $ds = $state.ORes
        if ($ds.Tables[0].Rows.Count -eq 0) { Set-Msg $d.Status 'Dokument nije pronađen (možda je u međuvremenu obrisan).' 'err'; return }
        $h = $ds.Tables[0].Rows[0]
        $d.Hdr = $h
        $en = [System.Globalization.CultureInfo]::GetCultureInfo('en-US')
        $txt = { param($v) if ($v -is [System.DBNull] -or $null -eq $v) { '-' } else { $s = ([string]$v).Trim(); if ($s) { $s } else { '-' } } }
        $dat = { param($v) if ($v -is [System.DBNull] -or $null -eq $v) { '-' } else { ([datetime]$v).ToString('dd.MM.yyyy') } }
        $broj = ([string]$h['Broj']).Trim()
        $d.Title.Text = $(if ($d.Kind -eq 'D') { "Dokument $broj" } else { "Narudžbenica $broj" })
        $d.Win.Title = "Cer IT - $($d.Title.Text)"
        $d.Sub.Text = "Vrsta $(([string]$h['Vrsta']).Trim()) - $(& $txt $h['VrstaNaziv'])    |    $(Get-OWhere $d.Conn)"
        $d.Datum.Text = & $dat $h['Datum']
        $d.Clerk.Text = & $txt $h['OdgovornaOsoba']
        if ($h.Table.Columns.Contains('OdgovornaOsobaIme')) {
            $ime = $(if ($h['OdgovornaOsobaIme'] -is [System.DBNull]) { '' } else { ([string]$h['OdgovornaOsobaIme']).Trim() })
            if ($ime -and $ime -ne $d.Clerk.Text) { $d.Clerk.Text = "$($d.Clerk.Text)   ($ime)" }
        }
        $niv = ($h.Table.Columns.Contains('Tip') -and [string]$h['Tip'] -eq 'Nivelacija')
        $pop = ($h.Table.Columns.Contains('Tip') -and [string]$h['Tip'] -eq 'Popis')
        $d.Niv = $niv; $d.Pop = $pop
        Show-Visible $d.Badge $niv
        Show-Visible $d.PopBadge $pop
        $d.Iznos.Text = $(if ($h['ZaPlacanje'] -is [System.DBNull]) { '-' } else { ([double]$h['ZaPlacanje']).ToString('N2', $en) })
        $d.Kupac.Text = & $txt $h['Kupac']
        $d.KupacNaziv.Text = $(if ($h['KupacNaziv'] -is [System.DBNull]) { '' } else { ([string]$h['KupacNaziv']).Trim() })
        if ($niv) {
            # nivelacija: objekat je u polju kupca (acReceiver), online od - do, odjeljenje; kupac se ne mijenja
            $d.Lbl2.Text = 'Online od - do'; $d.Lbl3.Text = 'Odjeljenje'; $d.LblKupac.Text = 'Objekat'
            $d.V2.Text = "$(& $dat $h['OnlineOd'])   -   $(& $dat $h['OnlineDo'])"
            $d.V3.Text = & $txt $h['Odjeljenje']
            Show-Visible $d.BtnBuyer $false
            $flags = @()
            if ([string]$h['Proknjizen'] -eq 'DA') { $flags += 'proknjižen' }
            if ([string]$h['Fiskalizovan'] -eq 'DA') { $flags += 'fiskalizovan' }
            $d.V4.Text = $(if ($flags.Count -gt 0) { $flags -join ', ' } else { 'nije proknjižen' })
        }
        elseif ($pop) {
            # popis (inventar): skladiste, odjeljenje, status, referent, zapisnik, popis, napomena; kupac i nosilac se ne mijenjaju
            $d.Title.Text = "Popis $broj"
            $d.Win.Title = "Cer IT - $($d.Title.Text)"
            $d.Lbl2.Text = 'Skladište'; $d.Lbl3.Text = 'Odjeljenje'; $d.Lbl4.Text = 'Stanje'; $d.LblKupac.Text = 'Referent'
            $d.V2.Text = (@(([string]$h['Objekat']).Trim(), ([string]$h['ObjekatNaziv']).Trim()) | Where-Object { $_ }) -join '   '
            $d.V3.Text = & $txt $h['Odjeljenje']
            $flags = @()
            if ([string]$h['Proknjizen'] -eq 'DA') { $flags += 'proknjižen' }
            $d.V4.Text = $(if ($flags.Count -gt 0) { $flags -join ', ' } else { 'nije proknjižen' })
            $d.Kupac.Text = & $txt $h['Referent']
            $d.KupacNaziv.Text = ([string]$h['ReferentIme']).Trim()
            Show-Visible $d.BtnBuyer $false; Show-Visible $d.CdBar $false; Show-Visible $d.PopRow $true
            $d.PopZap.Text = (@(([string]$h['ZapisnikBr']).Trim(), (& $dat $h['OnlineOd'])) | Where-Object { $_ -and $_ -ne '-' }) -join '   '
            $d.PopPop.Text = (@(([string]$h['PopisBr']).Trim(), (& $dat $h['OnlineDo'])) | Where-Object { $_ -and $_ -ne '-' }) -join '   '
            if (-not $d.PopZap.Text) { $d.PopZap.Text = '-' }; if (-not $d.PopPop.Text) { $d.PopPop.Text = '-' }
            $d.PopNote.Text = $(if (([string]$h['Napomena']).Trim()) { ([string]$h['Napomena']).Trim() } else { '-' })
        }
        elseif ($d.Kind -eq 'D') {
            $d.V2.Text = & $dat $h['DatumFakture']
            $d.V3.Text = & $txt $h['Objekat']
            $flags = @()
            if ([string]$h['Proknjizen'] -eq 'DA') { $flags += 'proknjižen' }
            if ([string]$h['Fiskalizovan'] -eq 'DA') { $flags += 'fiskalizovan' }
            $d.V4.Text = $(if ($flags.Count -gt 0) { $flags -join ', ' } else { 'nije proknjižen ni fiskalizovan' })
        } else {
            $d.V2.Text = & $txt $h['Skladiste']
            $d.V3.Text = & $txt $h['Status']
            $d.V4.Text = $(if ([string]$h['Zavrsena'] -eq 'DA') { 'DA (prenesena u dokument)' } else { 'ne' })
            $d.Prim.Text = & $txt $h['Primalac']
            $d.PrimNaziv.Text = $(if ($h['PrimalacNaziv'] -is [System.DBNull]) { '' } else { ([string]$h['PrimalacNaziv']).Trim() })
        }
        $items = $ds.Tables[1]
        if (-not $d.ColsDone) { Add-ODocModalColumns $niv $pop }
        $d.Extra = ''
        Show-Visible $d.StatusBadge ($niv -or $pop)
        Show-Visible $d.Win.FindName('DocPdf') (-not $niv)          # nivelacija nema oblik za ispis
        if ($pop) {
            # popis: status potvrde i zbirovi kao u Pantheonu (razlika x cijena)
            $st = $(if ($h['StatusNiv'] -is [System.DBNull]) { '' } else { ([string]$h['StatusNiv']).Trim() })
            $ok = ($st -eq 'P')
            $d.LblIznos.Text = 'Status'
            $d.Iznos.Text = $(if ($ok) { 'Potvrđen - P' } elseif ($st) { "Nepotvrđen - $st" } else { 'Nepotvrđen' })
            $d.Iznos.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($ok) { 'OkBrush' } else { 'ErrBrush' }))
            $d.StatusBadgeText.Text = $(if ($ok) { 'Potvrđen' } else { 'Nepotvrđen' })
            $d.StatusBadge.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color][System.Windows.Media.ColorConverter]::ConvertFromString($(if ($ok) { '#2E9E5B' } else { '#D64545' })))
            $mpc = 0.0; $pc = 0.0; $uk = 0.0; $inv = 0.0; $nr = 0
            foreach ($ir in $items.Rows) {
                $rz = [double]$ir['Razlika']
                $mpc += $rz * [double]$ir['MPC']; $pc += $rz * [double]$ir['ProdajnaC']; $uk += $rz * [double]$ir['CijenaVrij']; $inv += [double]$ir['Inventar'] * [double]$ir['CijenaVrij']
                if ($rz -ne 0) { $nr++ }
            }
            foreach ($pr in @(@($d.PopMpc, $mpc), @($d.PopPc, $pc), @($d.PopUk, $uk), @($d.PopInv, $inv))) {
                $pr[0].Text = ([double]$pr[1]).ToString('N2', $en)
                $pr[0].SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ([double]$pr[1] -lt 0) { 'ErrBrush' } else { 'TextBrush' }))
            }
            $d.Extra = "Stavki sa razlikom: $nr    |    Ukupno (razlika × cijena za vrijed.): $($uk.ToString('N2', $en))"
        }
        if ($niv) {
            # nivelacija: umjesto "Za placanje" status potvrde (acVerifyStatus: P = potvrdjen)
            $st = $(if ($h['StatusNiv'] -is [System.DBNull]) { '' } else { ([string]$h['StatusNiv']).Trim() })
            $ok = ($st -eq 'P')
            $d.LblIznos.Text = 'Status'
            $d.Iznos.Text = $(if ($ok) { 'Potvrđen - P' } elseif ($st) { "Nije potvrđen - $st" } else { 'Nije potvrđen' })
            $d.Iznos.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $(if ($ok) { 'OkBrush' } else { 'ErrBrush' }))
            $d.StatusBadgeText.Text = $(if ($ok) { 'Potvrđena' } else { 'Nije potvrđena' })
            $d.StatusBadge.Background = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.Color][System.Windows.Media.ColorConverter]::ConvertFromString($(if ($ok) { '#2E9E5B' } else { '#D64545' })))
        }
        $items.Columns['Oznaci'].ReadOnly = $false
        if ($null -ne $keepIds) { foreach ($r in $items.Rows) { $r['Oznaci'] = $keepIds.ContainsKey("$($r['Id'])") } }
        $d.Grid.ItemsSource = $items.DefaultView
        $d.ItemsTitle.Text = "Stavke ($($items.Rows.Count))"
        # otvoreno iz pretrage po identima: izaberi (ne oznacava se kvacicom) i prikazi prvi red trazenog artikla
        if (-not $d.IdentShown -and $d.Kind -eq 'D' -and $state.ODIdents -and $state.ODIdents.All.Count -gt 0) {
            $d.IdentShown = $true
            $hits = 0; $first = $null
            foreach ($rv in $items.DefaultView) {
                $idv = ([string]$rv['Ident']).Trim()
                $hit = $false
                foreach ($x in $state.ODIdents.Exact) { if ($idv -eq $x) { $hit = $true; break } }
                if (-not $hit) { foreach ($x in $state.ODIdents.Wild) { if ($idv -like $x) { $hit = $true; break } } }
                if ($hit) { $hits++; if ($null -eq $first) { $first = $rv } }
            }
            if ($null -ne $first) {
                $d.Grid.SelectedItem = $first
                $d.Grid.ScrollIntoView($first)
                $d.ItemsTitle.Text = "Stavke ($($items.Rows.Count))    ·    traženi artikal: $hits $(if ($hits -eq 1) { 'stavka (izabrana)' } else { 'stavki, prva izabrana' })"
            }
        }
        Update-ODocModalCount
    }
    catch { Set-Msg $d.Status ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $d.Win $false }
}

function Invoke-ODocModalShortcut($e) {
    $d = $state.Doc
    if ($null -eq $d) { return $false }
    if (Test-TextFocus) { return $false }
    $ctrl = Test-CtrlDown
    if ($ctrl -and $e.Key -eq 'A') { Set-OChecked $d.Grid $true; Update-ODocModalCount; return $true }
    if ($ctrl -and $e.Key -eq 'D') { Set-OChecked $d.Grid $false; Update-ODocModalCount; return $true }
    if ($e.Key -eq 'Space' -and $d.Grid.IsKeyboardFocusWithin) {
        $item = $d.Grid.SelectedItem
        if ($item -is [System.Data.DataRowView]) { Set-Check $item (-not ([bool]$item['Oznaci'])); Update-ODocModalCount }
        return $true
    }
    return $false
}

function Select-ODocModalCd {
    $d = $state.Doc
    $r = Show-OPicker $d.Conn 'Izbor nosioca troška' 'Pretraga po šifri ili nazivu nosioca troška (tHE_CostDrv). Enter = traži, dvoklik = izaberi.' $sqlPickCostDrv $PickCdCols $d.Win
    if ($r) {
        $d.NewCd.Text = $r.Sifra
        $d.NewCd.ToolTip = "$($r.Sifra)`n$($r.Naziv)"
        $d.CdName = $r.Naziv
    }
}

function Invoke-ODocModalSetCd {
    $d = $state.Doc
    $nt = $d.NewCd.Text.Trim()
    if (-not $nt) { Set-Msg $d.Status 'Izaberi nosioca troška (dugme Izaberi...).' 'err'; return }
    $sel = Get-OChecked $d.Grid
    if ($sel.Count -eq 0) { Set-Msg $d.Status 'Označi bar jednu stavku (klik na red, Ctrl+klik, Ctrl+A = sve).' 'err'; return }
    $chg = @($sel | Where-Object { ([string]$_['Nosilac']).Trim() -ne $nt })
    if ($chg.Count -eq 0) { Set-Msg $d.Status "Sve označene stavke već imaju nosioca troška $nt." 'muted'; return }
    $broj = ([string]$d.Hdr['Broj']).Trim()
    $what = if ($d.Kind -eq 'D') { "dokumenta $broj" } else { "narudžbenice $broj" }
    $lines = @($chg | Select-Object -First 14 | ForEach-Object {
        "Rb. $($_['RedBr'])   $(([string]$_['Ident']).Trim())   $(([string]$_['Naziv']).Trim())   (sada: $(([string]$_['Nosilac']).Trim()))"
    })
    $msg = "Postaviti nosioca troška $nt$(if ($d.CdName) { " ($($d.CdName))" }) na $($chg.Count) stavki $what $(Get-OWhere $d.Conn)?`r`n`r`n" +
           (Format-OList $lines 14 $chg.Count)
    if ($d.Kind -eq 'D') { $msg += (Get-ODocWarn @($d.Hdr)) }
    if (-not (Show-Confirm $d.Win 'Nosilac troška na stavkama' $msg 'Postavi' $true)) { return }
    $ids = @($chg | ForEach-Object { [string]$_['Id'] })
    $sql = if ($d.Kind -eq 'D') { $sqlOpDocItemSetCd } else { $sqlOpOrdItemSetCd }
    $tag = if ($d.Kind -eq 'D') { "Dokument $broj" } else { "Narudzbenica $broj" }
    Set-Busy $d.Win $true
    try {
        Invoke-OSql $d.Conn $sql @{ '@key' = @{ Type = [System.Data.SqlDbType]::Char; Size = 13; Value = [string]$d.Key }
                                    '@ids' = (New-OXmlParam $ids); '@nt' = (New-OVarchar $nt 16) } 'scalar'
        $n = [int]$state.ORes
        if ($n -lt 0) { Set-Msg $d.Status "Nosilac troška '$nt' ne postoji u tHE_CostDrv - ništa nije izmijenjeno." 'err'; return }
        Write-AuditLog ("OPER    [$($d.Conn.Server) / $($d.Conn.Database)]  ${tag}: nosilac troska -> $nt na stavkama, izmijenjeno: $n : " +
                        (($chg | ForEach-Object { "Rb $($_['RedBr']) $(([string]$_['Ident']).Trim()) (bilo: $(([string]$_['Nosilac']).Trim()))" }) -join ' ; '))
        $d.Changed = $true
        Set-Busy $d.Win $false
        Update-ODocModal
        Set-Msg $d.Status "Nosilac troška $nt upisan na $n stavki." 'ok'
    }
    catch {
        Write-AuditLog "OPER    [$($d.Conn.Server) / $($d.Conn.Database)]  ${tag}: nosilac troska -> $nt NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $d.Status ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $d.Win $false }
}

function Invoke-ODocModalSetBuyer {
    $d = $state.Doc
    if ($null -eq $d.Hdr) { return }
    $r = Show-OPicker $d.Conn 'Izbor kupca' 'Pretraga po šifri (acSubject), nazivu, poreskom ili matičnom broju. Aktivni i kupci su prvi. Enter = traži, dvoklik = izaberi.' $sqlPickSubj $PickSubjCols $d.Win
    if (-not $r) { return }
    $kupac = $r.Sifra
    $old = ([string]$d.Hdr['Kupac']).Trim()
    $oldName = $(if ($d.Hdr['KupacNaziv'] -is [System.DBNull]) { '' } else { ([string]$d.Hdr['KupacNaziv']).Trim() })
    $cons = ($d.Kind -eq 'O' -and $d.Cons.IsChecked -eq $true)
    $oldPrim = $(if ($d.Kind -eq 'O') { ([string]$d.Hdr['Primalac']).Trim() } else { '' })
    if ($kupac -eq $old -and (-not $cons -or $oldPrim -eq $kupac)) { Set-Msg $d.Status "Dokument već ima kupca $kupac." 'muted'; return }
    $broj = ([string]$d.Hdr['Broj']).Trim()
    $what = if ($d.Kind -eq 'D') { "dokumenta $broj" } else { "narudžbenice $broj" }
    $msg = "Promijeniti kupca $what $(Get-OWhere $d.Conn)?`r`n`r`n$old  $(if ($oldName) { "($oldName)" })`r`n   ->  $kupac  $(if ($r.Naziv) { "($($r.Naziv))" })"
    if ($cons) { $msg += "`r`n`r`nPrimalac: $oldPrim  ->  $kupac" }
    if ($d.Kind -eq 'D') { $msg += (Get-ODocWarn @($d.Hdr)) }
    elseif ([string]$d.Hdr['Zavrsena'] -eq 'DA') {
        $msg += "`r`n`r`nPAŽNJA: narudžbenica je u Pantheonu već zaključena (prenesena u račun ili otpremnicu). Kupac na tim dokumentima se ovim ne mijenja."
    }
    if (-not (Show-Confirm $d.Win 'Kupac' $msg 'Promijeni kupca' $true)) { return }
    $tag = if ($d.Kind -eq 'D') { "Dokument $broj" } else { "Narudzbenica $broj" }
    Set-Busy $d.Win $true
    try {
        if ($d.Kind -eq 'D') {
            Invoke-OSql $d.Conn $sqlOpDocSetBuyer @{ '@keys' = (New-OXmlParam @($d.Key)); '@kupac' = (New-OVarchar $kupac 30) } 'scalar'
        } else {
            Invoke-OSql $d.Conn $sqlOpOrdSetBuyer @{ '@keys' = (New-OXmlParam @($d.Key)); '@kupac' = (New-OVarchar $kupac 30)
                                                     '@iPrimalac' = [int]$(if ($cons) { 1 } else { 0 }) } 'scalar'
        }
        $n = [int]$state.ORes
        if ($n -lt 0) { Set-Msg $d.Status "Kupac '$kupac' ne postoji u tHE_SetSubj - ništa nije izmijenjeno." 'err'; return }
        Write-AuditLog "OPER    [$($d.Conn.Server) / $($d.Conn.Database)]  ${tag}: kupac $old -> $kupac$(if ($cons) { " (i primalac, bilo: $oldPrim)" })"
        $d.Changed = $true
        Set-Busy $d.Win $false
        Update-ODocModal
        Set-Msg $d.Status "Kupac $kupac upisan." 'ok'
    }
    catch {
        Write-AuditLog "OPER    [$($d.Conn.Server) / $($d.Conn.Database)]  ${tag}: kupac -> $kupac NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $d.Status ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $d.Win $false }
}
