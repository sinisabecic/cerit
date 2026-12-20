
# ---------- Kolone ----------
function New-OCheckColumn($grid, $win = $null) {
    if ($null -eq $win) { $win = $oWin }
    $m = New-Object System.Windows.Controls.CheckBox
    $m.IsThreeState = $true
    $m.IsChecked = $false
    $m.HorizontalAlignment = [System.Windows.HorizontalAlignment]::Center
    $m.ToolTip = 'Označi / poništi sve'
    $c = New-Object System.Windows.Controls.DataGridTemplateColumn
    $c.Header = $m
    $c.CellTemplate = $win.FindResource('CheckCell')
    $c.Width = New-Object System.Windows.Controls.DataGridLength(48)
    $c.CanUserSort = $false
    $c.CanUserResize = $false
    $c.CanUserReorder = $false
    $c.HeaderStyle = $win.FindResource('HdrCenter')
    [void]$grid.Columns.Add($c)
    return $m
}
function Add-OColumns($grid, $specs) { foreach ($sp in $specs) { [void]$grid.Columns.Add((New-TextColumn $sp $oWin)) } }

$owMaster = New-OCheckColumn $owGrid
Add-OColumns $owGrid @(
    @{ Path = 'Ident';         Head = 'Ident';          W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';         Head = 'Naziv';          W = 2.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Klasifikacija'; Head = 'Klasifikacija';  W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Proizvodjac';   Head = 'Proizvođač';     W = 1.3; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Webshop';       Head = 'Webshop';        W = 0.7; Cell = 'CellOn';     Hdr = 'HdrCenter' },
    @{ Path = 'Atena';         Head = 'Atena';          W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Aktivan';       Head = 'Aktivan';        W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter' }
)
$oaMaster = New-OCheckColumn $oaGrid
# Kolone tabele Artikli. Base = osnovna (podrazumijevano prikazana), Big = veliki tekst koji se ucitava samo kad je
# kolona prikazana (Sql = izraz za __EXTRA__). Label = naziv u izboru kolona. Pic (3.37.0) = slicica artikla (SlikaB = velicina
# slike u bajtovima); prikaz se pamti posebno ([Operacije] ArtikliSlika = 0 / 1). 3.38.0: nije medju osnovnim kolonama i
# podrazumijevano je sakrivena (samo ArtikliSlika = 1 je prikazuje).
$ArtCols = @(
    @{ Path = 'SlikaB';          Head = 'Slika artikla';    W = 96;  Hdr = 'HdrCenter'; Pic = $true; Label = 'Slika artikla' },
    @{ Path = 'Ident';           Head = 'Ident';            W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true; Fixed = $true },
    @{ Path = 'Naziv';           Head = 'Naziv';            W = 2.6; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
    @{ Path = 'Klasifikacija';   Head = 'Klasifikacija';    W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true; Label = 'Primarna klasifikacija' },
    @{ Path = 'Proizvodjac';     Head = 'Proizvođač';       W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true; Label = 'Proizvođač (polje po želji)' },
    @{ Path = 'Brend';           Head = 'Brend';            W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true; Label = 'Brend (atribut)' },
    @{ Path = 'Webshop';         Head = 'Webshop';          W = 0.7; Cell = 'CellOn';     Hdr = 'HdrCenter'; Base = $true },
    @{ Path = 'Atena';           Head = 'Atena';            W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Label = 'Prikaži u Ateni' },
    @{ Path = 'Outlet';          Head = 'Outlet';           W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Label = 'Outlet (atribut)' },
    @{ Path = 'Akcija';          Head = 'Akcija (atr.)';         W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $false; Label = 'Akcija (atribut)' },      # 3.62.0
    @{ Path = 'Cijena';          Head = 'Cijena';           W = 0.9; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Label = 'Cijena (zaključana / otključana)' },
    @{ Path = 'Aktivan';         Head = 'Aktivan';          W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true },
    @{ Path = 'Zaliha';          Head = 'Zaliha';           W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true; Fmt = 'N2'; Label = 'Zaliha (zbir objekata)' },
    # Akc (3.33.0): cijena umanjena za aktivni akcijski popust; stara (redovna) precrtana, oblacic do kad traje popust
    @{ Path = 'OsnovnaCijena';   Head = 'Cijena sa PDV';    W = 0.9; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true; Fmt = 'N2'; Akc = 'PriceAkcCell'; AkcOld = 'StaraCijena'; Label = 'Cijena sa PDV (u objektima, sa akcijskim popustom)' },
    @{ Path = 'CijenaBezPDV';    Head = 'Cijena bez PDV';   W = 0.9; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Akc = 'PriceAkcBezCell'; AkcOld = 'StaraCijenaBez'; Label = 'Cijena bez PDV (u objektima, sa akcijskim popustom)' },
    @{ Path = 'StaraCijena';     Head = 'Redovna sa PDV';   W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Label = 'Redovna cijena sa PDV (prije akcijskog popusta)' },
    @{ Path = 'AkcPopust';       Head = 'Akcija %';         W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Label = 'Akcijski popust % (aktivni)' },
    @{ Path = 'AkcDo';           Head = 'Akcija do';        W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy'; Label = 'Akcijski popust traje do' },
    @{ Path = 'CijeneRazlicite'; Head = 'Razl. cijene';     W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Label = 'Različite cijene po objektima (DA)' },
    @{ Path = 'CijenaSifSa';     Head = 'Šifarnik sa PDV';  W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Label = 'Cijena sa PDV iz šifarnika' },
    @{ Path = 'CijenaSifBez';    Head = 'Šifarnik bez PDV'; W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Label = 'Cijena bez PDV iz šifarnika' },
    # 3.49.0: marza % (anRTPriceP - Pantheon: Kalkulacija, Prodajna bez PDV, Marza %), u objektima kao i cijena
    @{ Path = 'Marza';           Head = 'Marža %';          W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Label = 'Marža % (prodajna bez PDV, u objektima)' },
    @{ Path = 'Unesen';          Head = 'Unesen';           W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Fmt = 'dd.MM.yyyy'; Label = 'Datum unosa' },
    @{ Path = 'Dobavljac';       Head = 'Primarni dobavljač'; W = 1.3; Cell = 'CellLeft'; Hdr = 'HdrLeft' },
    @{ Path = 'SifraDob';        Head = 'Dobavljačeva šifra'; W = 1.0; Cell = 'CellLeft'; Hdr = 'HdrLeft' },
    @{ Path = 'Barkod';          Head = 'Barkod';           W = 1.0; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Label = 'Barkod artikla' },
    @{ Path = 'Sirina';          Head = 'Širina';           W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = '0.######' },
    @{ Path = 'Dubina';          Head = 'Dubina';           W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = '0.######' },
    @{ Path = 'Visina';          Head = 'Visina';           W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = '0.######' },
    @{ Path = 'NetoTezina';      Head = 'Neto težina';      W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = '0.######' },
    @{ Path = 'BrutoTezina';     Head = 'Bruto težina';     W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = '0.######' },
    @{ Path = 'JM';              Head = 'Glavna JM';        W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Label = 'Glavna jedinica mjere' },
    @{ Path = 'JMPojed';         Head = 'Pojedinačna JM';   W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Label = 'Pojedinačna jedinica mjere' },
    @{ Path = 'KolPak';          Head = 'Kol. u pakovanju'; W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = '0.######'; Label = 'Broj količine u pakovanju' },
    @{ Path = 'JMZbirna';        Head = 'Zbirna JM';        W = 0.6; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Label = 'Zbirna jedinica mjere' },
    @{ Path = 'Uvoznik';         Head = 'Uvoznik';          W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Label = 'Uvoznik (polje po želji)' },
    @{ Path = 'ZemljaPorijekla'; Head = 'Zemlja porijekla'; W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Label = 'Zemlja porijekla (polje po želji)' },
    @{ Path = 'Sastav';          Head = 'Sastav';           W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Label = 'Sastav (polje po želji)' },
    @{ Path = 'Opis';            Head = 'Opis';             W = 2.0; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Big = $true; Sql = 'LEFT(si.acDescr, 4000)' },
    @{ Path = 'TehSpec';         Head = 'Tehnološke specifikacije'; W = 2.0; Cell = 'CellLeft'; Hdr = 'HdrLeft'; Big = $true; Sql = 'LEFT(si.acTechProcedure, 4000)' }
)
# Prikazane kolone: iz config.ini ([Operacije] ArtikliKolone) ili osnovne
$artShow = @{}
if ($ArtColsRaw) { foreach ($k in ($ArtColsRaw -split ',')) { if ($k.Trim()) { $artShow[$k.Trim()] = $true } } }
$state.OACols = @{}
$colsTable = New-Object System.Data.DataTable
[void]$colsTable.Columns.Add('Prikazi', [bool])
[void]$colsTable.Columns.Add('Key', [string])
[void]$colsTable.Columns.Add('Naziv', [string])
foreach ($c in $ArtCols) {
    if ($c.Pic) {
        # slicica artikla (3.37.0): sablon PicCell, slika u Tag reda (19-Slike.ps1); u Excel / PDF ide slika izabrane velicine
        $col = New-Object System.Windows.Controls.DataGridTemplateColumn
        $col.Header = $c.Head
        $col.CellTemplate = $oWin.FindResource('PicCell')
        $col.HeaderStyle = $oWin.FindResource($c.Hdr)
        $col.Width = New-Object System.Windows.Controls.DataGridLength($c.W)
        $col.CanUserResize = $false
        $col.SortMemberPath = $c.Path
        $col.IsReadOnly = $true
        [System.Windows.Automation.AutomationProperties]::SetItemStatus($col, 'N')     # 3.44.0: bez filtera u zaglavlju
        [void]$ExportPicCols.Add($col)
    } elseif ($c.Akc) {
        # cijena sa akcijskim popustom: precrtana redovna + nova (3.42.0: i u Excelu / PDF-u - $ExportAkc)
        $col = New-Object System.Windows.Controls.DataGridTemplateColumn
        $col.Header = $c.Head
        $col.CellTemplate = $oWin.FindResource($c.Akc)
        $col.HeaderStyle = $oWin.FindResource($c.Hdr)
        $col.Width = New-Object System.Windows.Controls.DataGridLength($c.W, [System.Windows.Controls.DataGridLengthUnitType]::Star)
        $col.MinWidth = 60
        $col.SortMemberPath = $c.Path
        $col.IsReadOnly = $true
        [void]$ExportExtra.Add([pscustomobject]@{ Col = $col; Path = $c.Path })
        [void]$ExportAkc.Add([pscustomobject]@{ Col = $col; Old = $c.AkcOld })
    } else { $col = New-TextColumn $c $oWin }
    $vis = if ($c.Fixed) { $true } elseif ($c.Pic) { [string]$state.IniSaved['Operacije/ArtikliSlika'] -eq '1' } elseif ($ArtColsRaw) { $artShow.ContainsKey($c.Path) } else { [bool]$c.Base }
    $col.Visibility = if ($vis) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    [void]$oaGrid.Columns.Add($col)
    $state.OACols[$c.Path] = $col
    if (-not $c.Fixed) { [void]$colsTable.Rows.Add([bool]$vis, [string]$c.Path, [string]$(if ($c.Label) { $c.Label } else { $c.Head })) }
}
$state.OAColsTable = $colsTable
$odMaster = New-OCheckColumn $odGrid
# Kolone tabele Dokumenti. Base = podrazumijevano prikazana; Badge = oznaka (Tip); Big = ucitava se samo kad je prikazana;
# Export = kolona rezultata koja ide u Excel umjesto prikazane (Proizvodi: svaki artikal u svom redu celije).
$DocCols = @(
    @{ Path = 'Broj';            Head = 'Broj';           W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true; Fixed = $true },
    @{ Path = 'Vrsta';           Head = 'Vrsta';          W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Label = 'Vrsta (šifra)' },
    @{ Path = 'VrstaNaziv';      Head = 'Naziv vrste';    W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
    @{ Path = 'Tip';             Head = 'Tip';            W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true; Badge = $true; Label = 'Tip (oznaka Nivelacija)' },
    @{ Path = 'Datum';           Head = 'Datum';          W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'DatumFakture';    Head = 'Dat. fakture';   W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Fmt = 'dd.MM.yyyy'; Label = 'Datum fakture' },
    @{ Path = 'Kupac';           Head = 'Kupac';          W = 1.6; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
    @{ Path = 'Objekat';         Head = 'Objekat';        W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
    @{ Path = 'ZaPlacanje';      Head = 'Za plaćanje';    W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight';  Base = $true; Fmt = 'N2' },
    @{ Path = 'Stavki';          Head = 'Stavki';         W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Label = 'Broj stavki' },
    @{ Path = 'BezNT';           Head = 'Bez NT';         W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Label = 'Stavki bez nosioca troška' },
    @{ Path = 'Nosioci';         Head = 'Nosioci troška'; W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true },
    @{ Path = 'Proknjizen';      Head = 'Proknj.';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Label = 'Proknjižen' },
    @{ Path = 'Fiskalizovan';    Head = 'Fiskal.';        W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Base = $true; Label = 'Fiskalizovan' },
    @{ Path = 'OdgovornaOsoba';  Head = 'Odg. osoba';     W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Base = $true; Label = 'Odgovorna osoba' },
    @{ Path = 'ProizvodiKratko'; Head = 'Proizvodi';      W = 3.0; Cell = 'CellLeft';   Hdr = 'HdrLeft';   Big = $true; Export = 'Proizvodi'
       Label = 'Proizvodi (ident | naziv | količina JM)' },
    # trazeni artikal (pretraga po identima): prikazuju se sami kad se trazi po identima; brojevi kad je na dokumentu jedna takva stavka
    @{ Path = 'TrazeniKratko';   Head = 'Traženi artikal';      W = 2.6; Cell = 'CellLeft';  Hdr = 'HdrLeft';  Export = 'TrazeniArtikli'; Auto = 'Svi' },
    @{ Path = 'ArtKol';          Head = 'Kol. (art.)';          W = 0.6; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N3'; Auto = 'Obicni' },
    @{ Path = 'ArtCijena';       Head = 'Cijena (art.)';        W = 0.7; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N4'; Auto = 'Obicni' },
    @{ Path = 'ArtRabat';        Head = 'Rabat % (art.)';       W = 0.6; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N2'; Auto = 'Obicni' },
    @{ Path = 'ArtVrijednost';   Head = 'Vrijednost (art.)';    W = 0.7; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N2'; Auto = 'Obicni' },
    @{ Path = 'ArtStara';        Head = 'Stara cijena (art.)';  W = 0.7; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N4'; Auto = 'Niv' },
    @{ Path = 'ArtNova';         Head = 'Nova cijena (art.)';   W = 0.7; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N4'; Auto = 'Niv' },
    @{ Path = 'ArtProc';         Head = '% (art.)';             W = 0.5; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N2'; Auto = 'Niv' }
)
$DocColsRaw = [string]$state.IniSaved['Operacije/DokumentiKolone']
$state.ODAutoCols = New-Object System.Collections.ArrayList
$docShow = @{}
if ($DocColsRaw) { foreach ($k in ($DocColsRaw -split ',')) { if ($k.Trim()) { $docShow[$k.Trim()] = $true } } }
$state.ODCols = @{}
$docColsTable = New-Object System.Data.DataTable
[void]$docColsTable.Columns.Add('Prikazi', [bool])
[void]$docColsTable.Columns.Add('Key', [string])
[void]$docColsTable.Columns.Add('Naziv', [string])
foreach ($c in $DocCols) {
    if ($c.Badge) {
        # oznaka "Nivelacija" (dokumenti vrste Promjena cijene)
        $col = New-Object System.Windows.Controls.DataGridTemplateColumn
        $col.Header = $c.Head
        $col.CellTemplate = $oWin.FindResource('BadgeCell')
        $col.HeaderStyle = $oWin.FindResource($c.Hdr)
        $col.Width = New-Object System.Windows.Controls.DataGridLength($c.W, [System.Windows.Controls.DataGridLengthUnitType]::Star)
        $col.SortMemberPath = $c.Path
        $col.IsReadOnly = $true
        [void]$ExportExtra.Add([pscustomobject]@{ Col = $col; Path = $c.Path })
    } else {
        $col = New-TextColumn $c $oWin
        if ($c.Export) {
            [void]$ExportExtra.Add([pscustomobject]@{ Col = $col; Path = $c.Export })
            # cijeli spisak u oblacicu (u tabeli je u jednom redu)
            $es = New-Object System.Windows.Style([System.Windows.Controls.TextBlock], $oWin.FindResource($c.Cell))
            $es.Setters.Add((New-Object System.Windows.Setter([System.Windows.FrameworkElement]::ToolTipProperty, (New-Object System.Windows.Data.Binding($c.Export)))))
            $col.ElementStyle = $es
        }
    }
    if ($c.Auto) {                      # kolone trazenog artikla: nisu u izboru kolona, pali ih pretraga po identima
        $col.Visibility = [System.Windows.Visibility]::Collapsed
        [void]$odGrid.Columns.Add($col)
        $state.ODCols[$c.Path] = $col
        [void]$state.ODAutoCols.Add(@{ Col = $col; Kind = $c.Auto })
        continue
    }
    $vis = if ($c.Fixed) { $true } elseif ($DocColsRaw) { $docShow.ContainsKey($c.Path) } else { [bool]$c.Base }
    $col.Visibility = if ($vis) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    [void]$odGrid.Columns.Add($col)
    $state.ODCols[$c.Path] = $col
    if (-not $c.Fixed) { [void]$docColsTable.Rows.Add([bool]$vis, [string]$c.Path, [string]$(if ($c.Label) { $c.Label } else { $c.Head })) }
}
$state.ODColsTable = $docColsTable
$ooMaster = New-OCheckColumn $ooGrid
Add-OColumns $ooGrid @(
    @{ Path = 'Broj';           Head = 'Broj';           W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Vrsta';          Head = 'Vrsta';          W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'VrstaNaziv';     Head = 'Naziv vrste';    W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Datum';          Head = 'Datum';          W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'Kupac';          Head = 'Kupac';          W = 1.6; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Primalac';       Head = 'Primalac';       W = 1.3; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Skladiste';      Head = 'Skladište';      W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'ZaPlacanje';     Head = 'Za plaćanje';    W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'Status';         Head = 'Status';         W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Stavki';         Head = 'Stavki';         W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'OdgovornaOsoba'; Head = 'Odg. osoba';     W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' }
)
# 3.56.0: trazeni artikal (pretraga po identima) - prikazuju se same kad se trazi po identima, kao u Dokumentima
$state.OOAutoCols = New-Object System.Collections.ArrayList
foreach ($c in @(@{ Path = 'TrazeniKratko'; Head = 'Traženi artikal'; W = 2.6; Cell = 'CellLeft'; Hdr = 'HdrLeft'; Export = 'TrazeniArtikli' },
                 @{ Path = 'ArtKol'; Head = 'Kol. (art.)'; W = 0.6; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N3' })) {
    $col = New-TextColumn $c $oWin
    if ($c.Export) {
        [void]$ExportExtra.Add([pscustomobject]@{ Col = $col; Path = $c.Export })
        $es = New-Object System.Windows.Style([System.Windows.Controls.TextBlock], $oWin.FindResource($c.Cell))
        $es.Setters.Add((New-Object System.Windows.Setter([System.Windows.FrameworkElement]::ToolTipProperty, (New-Object System.Windows.Data.Binding($c.Export)))))
        $col.ElementStyle = $es
    }
    $col.Visibility = [System.Windows.Visibility]::Collapsed
    [void]$ooGrid.Columns.Add($col)
    [void]$state.OOAutoCols.Add($col)
}
