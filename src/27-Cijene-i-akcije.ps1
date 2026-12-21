
# =====================================================================
#  OPERACIJE - CIJENE I AKCIJE: dokumenti akcija, cijene po objektima, uvoz i uklanjanje akcijskih popusta
# =====================================================================
# Prikaz "Dokumenti": nivelacije iz Pantheona (vrste Promjena cijene) i dokumenti Cer IT-a (uvoz / uklanjanje / vracanje
# akcija; dbo._CerIT_Akcije, SETUP_-_Cer_IT_akcije.sql). Klik na dokument = njegovi artikli i akcijski popust SADA u objektu.
# Prikaz "Cijene po objektima": tHE_SetItemPriceForWrh (~1,3 mil. redova; kljuc acIdent + acWarehouse), najvise $PrcTop redova.
# Rabat je na artiklu (tHE_SetItem.anMaxRebate: 0 zakljucan, -1 otkljucan, > 0 ogranicen rabat).
# Uvoz akcija: Excel kao za Pantheon (A ident, B popust %, C datum od, D datum do; ostale kolone se ne citaju), za izabrane
# objekte. Uklanjanje: kolona Akcijski popust postaje prazna (popust 0, od i do prazni) - po dokumentima, stavkama, identima,
# klasifikacijama ili samo istekli popusti. Oboje: pregled prije upisa, jedna naredba UPDATE (bez transakcije) i dokument
# Cer IT-a sa prethodnim vrijednostima - svaki dokument se moze vratiti na stanje prije njega.
# Cijena 3 (anWSPrice2) se nikad ne upisuje; ako je nesto drugo (npr. triger) promijeni, SQL je odmah vraca.
$sqlOpPriceFind     = Get-CerText 'sql\OpPriceFind.sql'
$sqlOpPriceWh       = Get-CerText 'sql\OpPriceWh.sql'
$sqlOpPriceImpPrev  = Get-CerText 'sql\OpPriceImpPreview.sql'
$sqlOpPriceImpApply = Get-CerText 'sql\OpPriceImpApply.sql'
$sqlOpPriceRestore  = Get-CerText 'sql\OpPriceRestore.sql'
$sqlAkcDocFind      = Get-CerText 'sql\AkcDocFind.sql'
$sqlAkcDocItems     = Get-CerText 'sql\AkcDocItems.sql'
$sqlAkcRemove       = Get-CerText 'sql\AkcRemove.sql'
$sqlAkcRevert       = Get-CerText 'sql\AkcRevert.sql'
$akcXaml   = Get-CerText 'xaml\akcije.xaml'
$akcRmXaml = Get-CerText 'xaml\akcUkloni.xaml'
$PrcTop = 5000
$AkcTop = 1000                       # najvise dokumenata po pretrazi
$AkcRmTop = 2000                     # najvise redova u pregledu uklanjanja (broj je uvijek tacan)
$AkcSetupFile = 'SETUP_-_Cer_IT_akcije.sql'
$PrcBackupDir = Join-Path $cfgDir 'Rezervne kopije'
$state.Prc = @{ Conn = $null; Wh = $null; WhKey = ''; WhSel = (New-Object 'System.Collections.Generic.HashSet[string]'); PopClosed = [datetime]::MinValue }
$state.Akc = @{ View = 'D'; Conn = $null; Want = ''; ItemsKey = ''; Loading = $false; Doc = $null; Extra = ''; LogOk = @{}
                WhSel = (New-Object 'System.Collections.Generic.HashSet[string]'); PopClosed = [datetime]::MinValue }

# ---------- elementi: prikaz cijena po objektima ----------
$ocIdent = $oWin.FindName('TxtIdentOC'); $ocName = $oWin.FindName('TxtNameOC'); $ocUser = $oWin.FindName('TxtUserOC')
$ocCmbRab = $oWin.FindName('CmbRabOC'); $ocCmbPop = $oWin.FindName('CmbPopOC')
$ocFrom = $oWin.FindName('TxtFromOC'); $ocTo = $oWin.FindName('TxtToOC')
$ocBtnWh = $oWin.FindName('BtnWhOC'); $ocWhText = $oWin.FindName('TxtWhOC'); $ocPopWh = $oWin.FindName('PopWhOC'); $ocPnlWh = $oWin.FindName('PnlWhOC')
$ocGrid = $oWin.FindName('GridOC'); $ocCount = $oWin.FindName('CountOC'); $ocStatus = $oWin.FindName('StatusOC')
$ocPnlFlt = $oWin.FindName('PnlFltPrcAK'); $ocView = $oWin.FindName('ViewPrcAK')
# ---------- elementi: prikaz dokumenata ----------
$akHint = $oWin.FindName('HintAK'); $akRbDocs = $oWin.FindName('RbDocsAK'); $akRbPrices = $oWin.FindName('RbPricesAK')
$akPnlFlt = $oWin.FindName('PnlFltDocAK'); $akView = $oWin.FindName('ViewDocAK')
$akCmbPeriod = $oWin.FindName('CmbPeriodAK'); $akPeriodInfo = $oWin.FindName('PeriodInfoAK')
$akPnlFrom = $oWin.FindName('PnlFromAK'); $akPnlTo = $oWin.FindName('PnlToAK'); $akFrom = $oWin.FindName('TxtFromAK'); $akTo = $oWin.FindName('TxtToAK')
$akCmbSrc = $oWin.FindName('CmbSrcAK'); $akCmbPop = $oWin.FindName('CmbPopAK')
$akBtnWh = $oWin.FindName('BtnWhAK'); $akWhText = $oWin.FindName('TxtWhAK'); $akPopWh = $oWin.FindName('PopWhAK'); $akPnlWh = $oWin.FindName('PnlWhAK')
$akIdent = $oWin.FindName('TxtIdentAK'); $akKlas = $oWin.FindName('TxtKlasAK'); $akUser = $oWin.FindName('TxtUserAK'); $akBroj = $oWin.FindName('TxtBrojAK')
$akGridDoc = $oWin.FindName('GridDocAK'); $akGridItem = $oWin.FindName('GridItemAK'); $akCount = $oWin.FindName('CountDocAK')
$akItemsTitle = $oWin.FindName('ItemsTitleAK'); $akItemsInfo = $oWin.FindName('ItemsInfoAK')
$akBtnOpen = $oWin.FindName('BtnOpenDocAK'); $akBtnRevert = $oWin.FindName('BtnRevertAK'); $akBtnRemItems = $oWin.FindName('BtnRemItemsAK')
$akBtnExpItems = $oWin.FindName('BtnExpItemsAK'); $akBtnRem = $oWin.FindName('BtnRemAK')

foreach ($it in @('Svi', 'Zaključan (0)', 'Otključan (-1)', 'Ograničen rabat (> 0)')) { [void]$ocCmbRab.Items.Add($it) }
foreach ($it in @('Svi', 'Sa popustom', 'Popust važi danas', 'Bez popusta')) { [void]$ocCmbPop.Items.Add($it) }
$ocCmbRab.SelectedIndex = 0; $ocCmbPop.SelectedIndex = 0
$ocIdent.ToolTip = 'Jedan ili više identa (zarez, razmak ili novi red) = tačno ti; sa % obrazac, npr. 4102% = počinje sa 4102.'
$ocUser.ToolTip = 'Korisnik koji je cijenu unio ili zadnji mijenjao: korisničko ime ili ime i prezime (sadrži; kvačice nisu bitne).'
foreach ($tb in @($ocFrom, $ocTo)) { $tb.ToolTip = 'Datum, npr. 01.12.2026 (prazno = bez ograničenja). Ikona desno otvara kalendar.' }
$ocFrom.ToolTip = 'Popust počinje (adDiscountBegin) ovog dana ili kasnije.'
$ocTo.ToolTip = 'Popust se završava (adDiscountEnd) ovog dana ili ranije.'
foreach ($it in @('Svi', 'Nivelacije (Pantheon)', 'Cer IT (uvoz, uklanjanje)')) { [void]$akCmbSrc.Items.Add($it) }
foreach ($it in @('Svi dokumenti', 'Bar jedan artikal ima popust', 'Popust važi danas', 'Popust istekao', 'Nijedan artikal nema popust')) { [void]$akCmbPop.Items.Add($it) }
$akCmbSrc.SelectedIndex = 0; $akCmbPop.SelectedIndex = 0
$akCmbSrc.ToolTip = "Nivelacije = dokumenti vrste Promjena cijene iz Pantheona.`nCer IT = uvozi akcija iz Excela, uklanjanja i vraćanja (dokumenti CI-...)."
$akCmbPop.ToolTip = 'Stanje akcijskog popusta artikala dokumenta SADA, u objektu stavke (tHE_SetItemPriceForWrh).'
$akCmbPeriod.ToolTip = 'Period po datumu dokumenta. Opciono = upiši datum od i do. Bilo kad = svi datumi (uz artikal, broj dokumenta ili klasifikaciju).'
$akIdent.ToolTip = 'Dokument sadrži bar jedan od ovih artikala. Identi se odvajaju zarezom; % = obrazac (4102% = počinje sa 4102).'
$akKlas.ToolTip = 'Dokument sadrži artikal iz ove klasifikacije (tHE_SetItem.acClassif). Više njih: zarez ili razmak. P09% = sve koje počinju sa P09.'
$akUser.ToolTip = 'Ko je unio dokument ili odgovorna osoba (nivelacija), odnosno Windows korisnik / prijava (Cer IT); sadrži, kvačice nisu bitne.'
$akBroj.ToolTip = 'Broj nivelacije (npr. 26-1901-000012) ili dokumenta Cer IT-a (CI-12) - sadrži.'
$AkcHintDocs = 'Dokumenti kojima su mijenjane cijene i akcijski popusti: nivelacije iz Pantheona i uvozi / uklanjanja / vraćanja akcija iz Cer IT-a. Klik na dokument prikazuje njegove artikle i njihov akcijski popust sada u objektu; dvoklik na nivelaciju otvara prozor dokumenta. Svaki dokument Cer IT-a se može vratiti na stanje prije njega.'
$AkcHintPrices = 'Cijene artikala po objektima (tHE_SetItemPriceForWrh): kalkulacije, akcijski popust i period popusta. Uvoz akcija iz Excela (kao u Pantheonu): A ident, B popust %, C datum od, D datum do - za izabrane objekte, uz pregled prije upisa i mogućnost vraćanja.'

# ---------- kolone: cijene po objektima (glavne + ostale) ----------
$ocMaster = New-OCheckColumn $ocGrid
$PrcCols = @(
    @{ Path = 'Ident';          Head = 'Ident';               W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';          Head = 'Naziv';               W = 2.3; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Objekat';        Head = 'Objekat';             W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Rabat';          Head = 'Rabat';               W = 0.8; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Popust';         Head = 'Popust %';            W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'PopustOd';       Head = 'Popust od';           W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'PopustDo';       Head = 'Popust do';           W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'VaziDanas';      Head = 'Važi danas';          W = 0.55; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'MpSaPdv';        Head = 'MP sa PDV';           W = 0.75; Cell = 'CellRight'; Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'CijenaPopust';   Head = 'Sa popustom';         W = 0.8; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'MpBezPdv';       Head = 'MP bez PDV';          W = 0.75; Cell = 'CellRight'; Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'CijenaPopustRT'; Head = 'Sa popustom bez PDV'; W = 0.9; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'Vp';             Head = 'VP';                  W = 0.65; Cell = 'CellRight'; Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'StaraCijena';    Head = 'Stara cijena';        W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'Izmijenjen';     Head = 'Izmijenjen';          W = 0.95; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm' },
    @{ Path = 'Izmijenio';      Head = 'Izmijenio';           W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'MpProc';         Head = 'MP %';                W = 0.55; Cell = 'CellRight'; Hdr = 'HdrRight';  Fmt = 'N2'; Extra = $true },
    @{ Path = 'VpProc';         Head = 'VP %';                W = 0.55; Cell = 'CellRight'; Hdr = 'HdrRight';  Fmt = 'N2'; Extra = $true },
    @{ Path = 'Vp2';            Head = 'Cijena 3';            W = 0.65; Cell = 'CellRight'; Hdr = 'HdrRight';  Fmt = 'N2'; Extra = $true },
    @{ Path = 'Vp2Proc';        Head = 'Cijena 3 %';          W = 0.55; Cell = 'CellRight'; Hdr = 'HdrRight';  Fmt = 'N2'; Extra = $true },
    @{ Path = 'StaraProc';      Head = 'Stara %';             W = 0.55; Cell = 'CellRight'; Hdr = 'HdrRight';  Fmt = 'N2'; Extra = $true },
    @{ Path = 'Nabavna';        Head = 'Nabavna';             W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Extra = $true },
    @{ Path = 'Formula';        Head = 'Formula';             W = 0.55; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Extra = $true },
    @{ Path = 'Valuta';         Head = 'Valuta';              W = 0.5; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Extra = $true },
    @{ Path = 'Unesen';         Head = 'Unesen';              W = 0.95; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy HH:mm'; Extra = $true },
    @{ Path = 'Unio';           Head = 'Unio';                W = 0.7; Cell = 'CellLeft';   Hdr = 'HdrLeft'; Extra = $true },
    @{ Path = 'QId';            Head = 'QId';                 W = 0.55; Cell = 'CellRight'; Hdr = 'HdrRight'; Extra = $true }
)
foreach ($c in $PrcCols) { [void]$ocGrid.Columns.Add((New-TextColumn $c $oWin)) }      # Extra = skrivene dok se ne izaberu (dugme Kolone)
function Update-OPriceCount { Update-OCount $ocGrid $ocMaster $ocCount 'cijena' $state.PrcExtra }

# ---------- kolone: dokumenti i stavke dokumenta ----------
$akDocMaster = New-OCheckColumn $akGridDoc
$AkcDocCols = @(
    @{ Path = 'Vrsta';      Head = 'Vrsta';             W = 0.8;  Hdr = 'HdrLeft'; Badge = $true },
    @{ Path = 'Broj';       Head = 'Broj';              W = 1.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Datum';      Head = 'Datum';             W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'Objekti';    Head = 'Objekat / objekti'; W = 1.4;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'PeriodOd';   Head = 'Period od';         W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'PeriodDo';   Head = 'Period do';         W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'Promjena';   Head = 'Promjena';          W = 1.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Stavki';     Head = 'Stavki';            W = 0.45; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N0' },
    @{ Path = 'SaPopustom'; Head = 'Sa popustom';       W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N0' },
    @{ Path = 'VaziDanas';  Head = 'Važi danas';        W = 0.55; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N0' },
    @{ Path = 'Istekao';    Head = 'Istekao';           W = 0.5;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N0' },
    @{ Path = 'PopustSada'; Head = 'Popust sada';       W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter' },
    @{ Path = 'Korisnik';   Head = 'Korisnik';          W = 0.75; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Status';     Head = 'Status';            W = 1.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Opis';       Head = 'Opis / fajl';       W = 1.2;  Cell = 'CellLeft';   Hdr = 'HdrLeft' }
)
foreach ($c in $AkcDocCols) {
    if ($c.Badge) {
        # oznaka vrste: Nivelacija (Pantheon), Uvoz / Uklanjanje / Vraćanje (Cer IT); vraceni dokument je blijed
        $col = New-Object System.Windows.Controls.DataGridTemplateColumn
        $col.Header = $c.Head
        $col.CellTemplate = $oWin.FindResource('AkcBadgeCell')
        $col.HeaderStyle = $oWin.FindResource($c.Hdr)
        $col.Width = New-Object System.Windows.Controls.DataGridLength($c.W, [System.Windows.Controls.DataGridLengthUnitType]::Star)
        $col.MinWidth = 50
        $col.SortMemberPath = $c.Path
        $col.IsReadOnly = $true
        [void]$ExportExtra.Add([pscustomobject]@{ Col = $col; Path = $c.Path })
        [void]$akGridDoc.Columns.Add($col)
    } else {
        [void]$akGridDoc.Columns.Add((New-TextColumn $c $oWin))
    }
}
$akItemMaster = New-OCheckColumn $akGridItem
# Src: N = samo kod nivelacije, C = samo kod dokumenta Cer IT-a (ostale kolone uvijek)
$AkcItemCols = @(
    @{ Path = 'RedBr';              Head = '#';                 W = 0.35; Cell = 'CellRight';  Hdr = 'HdrRight' },
    @{ Path = 'Ident';              Head = 'Ident';             W = 0.8;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';              Head = 'Naziv';             W = 2.2;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Klasifikacija';      Head = 'Klasifikacija';     W = 0.9;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Objekat';            Head = 'Objekat';           W = 1.0;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'StaraCijena';        Head = 'Stara sa PDV';      W = 0.7;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Src = 'N' },
    @{ Path = 'NovaCijena';         Head = 'Nova sa PDV';       W = 0.7;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Src = 'N' },
    @{ Path = 'PromjenaProc';       Head = 'Promjena %';        W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Src = 'N' },
    @{ Path = 'PopustPrije';        Head = 'Popust prije';      W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Src = 'C' },
    @{ Path = 'OdPrije';            Head = 'Od prije';          W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy'; Src = 'C' },
    @{ Path = 'DoPrije';            Head = 'Do prije';          W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy'; Src = 'C' },
    @{ Path = 'PopustUpisan';       Head = 'Popust upisan';     W = 0.65; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2'; Src = 'C' },
    @{ Path = 'OdUpisan';           Head = 'Od upisano';        W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy'; Src = 'C' },
    @{ Path = 'DoUpisan';           Head = 'Do upisano';        W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy'; Src = 'C' },
    @{ Path = 'IzmijenjenoPoslije'; Head = 'Mijenjano poslije'; W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Src = 'C' },
    @{ Path = 'PopustSada';         Head = 'Popust sada';       W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'OdSada';             Head = 'Od';                W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'DoSada';             Head = 'Do';                W = 0.65; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'StanjePopusta';      Head = 'Stanje popusta';    W = 0.8;  Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'MpSaPdv';            Head = 'MP sa PDV';         W = 0.65; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'SaPopustom';         Head = 'Sa popustom';       W = 0.65; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'Cijena3';            Head = 'Cijena 3';          W = 0.6;  Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' }
)
$state.Akc.ItemCols = New-Object System.Collections.ArrayList
foreach ($c in $AkcItemCols) {
    $col = New-TextColumn $c $oWin
    [void]$akGridItem.Columns.Add($col)
    if ($c.Src) { [void]$state.Akc.ItemCols.Add(@{ Col = $col; Src = $c.Src }) }
}
$akItemsInfo.ToolTip = 'Popust sada / Od / Do / Stanje = kolona Akcijski popust u objektu stavke trenutno (tHE_SetItemPriceForWrh).'

# ---------- objekti (filteri i uvoz): spisak iz tabele cijena, jednom po bazi ----------
function Initialize-OPriceWh($conn) {
    if ($null -eq $conn) { $conn = Get-OConn $ocStatus; if (-not $conn) { return } }
    $key = "$($conn.Server)|$($conn.Database)"
    if ($null -ne $state.Prc.Wh -and $state.Prc.WhKey -eq $key) { return }
    Set-Busy $oWin $true
    try {
        Invoke-OSql $conn $sqlOpPriceWh @{} 'table' 120
        $list = New-Object System.Collections.ArrayList
        foreach ($r in $state.ORes.Tables[0].Rows) { [void]$list.Add([pscustomobject]@{ Objekat = ([string]$r['Objekat']).Trim(); Artikala = [int]$r['Artikala'] }) }
        $state.Prc.Wh = $list; $state.Prc.WhKey = $key
        $state.Prc.WhSel.Clear(); $state.Akc.WhSel.Clear()
        Update-OPriceWhList
        Update-AkcWhList
    }
    catch { Set-Msg $ocStatus ('Objekti se ne mogu učitati: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $oWin $false }
}
# Izbor objekata u padajucem spisku (zajednicko za oba prikaza; svaki ima svoj izbor)
function Update-CerWhPanel($panel, $sel, [scriptblock]$onChange) {
    $panel.Children.Clear()
    foreach ($wh in @($state.Prc.Wh)) {
        if ($null -eq $wh) { continue }
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = "{0}   ({1:N0})" -f $wh.Objekat, $wh.Artikala
        $cb.Tag = $wh.Objekat; $cb.Margin = New-Object System.Windows.Thickness(4, 3, 4, 3)
        $cb.IsChecked = $sel.Contains($wh.Objekat)
        $cb.Add_Click($onChange)
        [void]$panel.Children.Add($cb)
    }
}
function Get-CerWhText($sel) {
    $n = $sel.Count
    if ($n -eq 0) { return 'Svi objekti' }
    if ($n -eq 1) { return @($sel)[0] }
    if ($n -ge 5) { return "$n objekata" }
    return "$n objekta"
}
function Update-OPriceWhList { Update-CerWhPanel $ocPnlWh $state.Prc.WhSel { param($s, $e) if ($s.IsChecked -eq $true) { [void]$state.Prc.WhSel.Add([string]$s.Tag) } else { [void]$state.Prc.WhSel.Remove([string]$s.Tag) }; Update-OPriceWhText }; Update-OPriceWhText }
function Update-OPriceWhText {
    $ocWhText.Text = Get-CerWhText $state.Prc.WhSel
    $ocBtnWh.ToolTip = $(if ($state.Prc.WhSel.Count -eq 0) { 'Svi objekti' } else { (@($state.Prc.WhSel) | Sort-Object) -join "`n" })
}
function Set-OPriceWhAll([bool]$on) {
    $state.Prc.WhSel.Clear()
    foreach ($cb in $ocPnlWh.Children) { $cb.IsChecked = $on; if ($on) { [void]$state.Prc.WhSel.Add([string]$cb.Tag) } }
    Update-OPriceWhText
}
function Update-AkcWhList { Update-CerWhPanel $akPnlWh $state.Akc.WhSel { param($s, $e) if ($s.IsChecked -eq $true) { [void]$state.Akc.WhSel.Add([string]$s.Tag) } else { [void]$state.Akc.WhSel.Remove([string]$s.Tag) }; Update-AkcWhText }; Update-AkcWhText }
function Update-AkcWhText {
    $akWhText.Text = Get-CerWhText $state.Akc.WhSel
    $akBtnWh.ToolTip = $(if ($state.Akc.WhSel.Count -eq 0) { 'Svi objekti' } else { (@($state.Akc.WhSel) | Sort-Object) -join "`n" })
}
function Set-AkcWhAll([bool]$on) {
    $state.Akc.WhSel.Clear()
    foreach ($cb in $akPnlWh.Children) { $cb.IsChecked = $on; if ($on) { [void]$state.Akc.WhSel.Add([string]$cb.Tag) } }
    Update-AkcWhText
}
$ocBtnWh.Add_Click({
    if (([datetime]::Now - $state.Prc.PopClosed).TotalMilliseconds -lt 300) { return }
    if ($null -eq $state.Prc.Wh) { Initialize-OPriceWh $null }
    if ($null -ne $state.Prc.Wh) { $ocPopWh.IsOpen = $true }
})
$ocPopWh.Add_Closed({ $state.Prc.PopClosed = [datetime]::Now })
$oWin.FindName('BtnWhAllOC').Add_Click({ Set-OPriceWhAll $true })
$oWin.FindName('BtnWhNoneOC').Add_Click({ Set-OPriceWhAll $false })
$akBtnWh.Add_Click({
    if (([datetime]::Now - $state.Akc.PopClosed).TotalMilliseconds -lt 300) { return }
    if ($null -eq $state.Prc.Wh) { Initialize-OPriceWh $null }
    if ($null -ne $state.Prc.Wh) { $akPopWh.IsOpen = $true }
})
$akPopWh.Add_Closed({ $state.Akc.PopClosed = [datetime]::Now })
$oWin.FindName('BtnWhAllAK').Add_Click({ Set-AkcWhAll $true })
$oWin.FindName('BtnWhNoneAK').Add_Click({ Set-AkcWhAll $false })

# ---------- prikaz: Dokumenti / Cijene po objektima (izbor se pamti: config.ini [Operacije] AkcijePrikaz) ----------
function Set-AkcView([string]$v, [switch]$NoSave) {
    $docs = ($v -ne 'C')
    $state.Akc.View = $(if ($docs) { 'D' } else { 'C' })
    Show-Visible $akPnlFlt $docs; Show-Visible $akView $docs; Show-Visible $akCount $docs
    Show-Visible $ocPnlFlt (-not $docs); Show-Visible $ocView (-not $docs); Show-Visible $ocCount (-not $docs)
    $akHint.Text = $(if ($docs) { $AkcHintDocs } else { $AkcHintPrices })
    $name = $(if ($docs) { 'Dokumenti' } else { 'Cijene' })
    if (-not $NoSave -and [string]$state.IniSaved['Operacije/AkcijePrikaz'] -cne $name -and (Update-IniFile $IniFile ([ordered]@{ 'Operacije/AkcijePrikaz' = $name }))) { $state.IniSaved['Operacije/AkcijePrikaz'] = $name }
}
$akRbDocs.Add_Checked({ Set-AkcView 'D' })
$akRbPrices.Add_Checked({ Set-AkcView 'C' })

# ---------- period dokumenata (isti izbor kao u Dokumentima; pamti se posebno: config.ini [Operacije] AkcijePeriod) ----------
function Set-AkcPeriod {
    $p = [string]$akCmbPeriod.SelectedItem
    $custom = ($p -eq 'Opciono')
    foreach ($pn in @($akPnlFrom, $akPnlTo)) { $pn.Visibility = $(if ($custom) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }) }
    if ($p -eq $ODocPeriodAny) { $akFrom.Text = ''; $akTo.Text = ''; $akPeriodInfo.Text = 'svi datumi'; return }      # 3.56.0: Bilo kad (uz artikal, broj, klasifikaciju)
    if (-not $custom) {
        $r = Get-ODocPeriodRange $p (Get-Date)
        if ($null -ne $r) { $akFrom.Text = $r[0].ToString('dd.MM.yyyy'); $akTo.Text = $r[1].ToString('dd.MM.yyyy') }
    }
    $akPeriodInfo.Text = $(if ($custom) { '' } elseif ($akFrom.Text -eq $akTo.Text) { $akFrom.Text } else { "$($akFrom.Text) – $($akTo.Text)" })
}
foreach ($p in $ODocPeriods) { [void]$akCmbPeriod.Items.Add($p) }      # 3.56.0: i Bilo kad (uz artikal, broj dokumenta ili klasifikaciju; ne pamti se)
$akCmbPeriod.Add_SelectionChanged({
    Set-AkcPeriod
    $p = [string]$akCmbPeriod.SelectedItem
    if ($p -and $p -ne $ODocPeriodAny -and [string]$state.IniSaved['Operacije/AkcijePeriod'] -cne $p -and (Update-IniFile $IniFile ([ordered]@{ 'Operacije/AkcijePeriod' = $p }))) { $state.IniSaved['Operacije/AkcijePeriod'] = $p }
})
foreach ($tb in @($akFrom, $akTo)) { $tb.Add_TextChanged({ if ([string]$akCmbPeriod.SelectedItem -eq 'Opciono') { $akPeriodInfo.Text = '' } }) }

# ---------- tekst za kolone Promjena i Popust sada ----------
function Format-AkcNum($v) { return ([double]$v).ToString('0.##', [Globalization.CultureInfo]::InvariantCulture) }
function Format-AkcRange($min, $max, [string]$suffix) {
    if ($min -is [DBNull] -or $null -eq $min) { return '' }
    if ([double]$min -eq [double]$max) { return "$(Format-AkcNum $min)$suffix" }
    return "$(Format-AkcNum $min) – $(Format-AkcNum $max)$suffix"
}
function Get-AkcPromjena($r) {
    if ([string]$r['Izvor'] -eq 'N') {
        $t = Format-AkcRange $r['ProcMin'] $r['ProcMax'] ' %'
        return $(if ($t) { "cijena $t" } else { '' })
    }
    switch ([string]$r['Vrsta']) {
        'Uvoz'       { $t = Format-AkcRange $r['UpMin'] $r['UpMax'] ' %'; return $(if ($t) { "popust $t" } else { 'popust' }) }
        'Uklanjanje' { return 'popust uklonjen' }
        'Vraćanje'   { return $(if ($r['VezaId'] -isnot [DBNull]) { "stanje prije CI-$($r['VezaId'])" } else { 'stanje prije' }) }
    }
    return ''
}

# ---------- pretraga dokumenata ----------
function Get-AkcKlasPatterns([string]$text) {          # klasifikacije -> obrasci za LIKE (bez % = tacno ta)
    $out = New-Object System.Collections.ArrayList
    foreach ($v in (Get-OList $text)) {
        if ($v.Length -gt 40) { continue }
        if ($v.Contains('%')) { [void]$out.Add((ConvertTo-OPattern $v)) } else { [void]$out.Add(($v -replace '\[', '[[]' -replace '_', '[_]')) }
    }
    return ,$out
}
function Update-AkcDocs {
    $conn = Get-OConn $ocStatus
    if (-not $conn) { return }
    Initialize-OPriceWh $conn
    $akPopWh.IsOpen = $false
    Set-AkcPeriod
    $od = ConvertTo-ODate $akFrom.Text; $do = ConvertTo-ODate $akTo.Text
    if (-not $od.Ok) { Set-Msg $ocStatus "Datum od: '$($akFrom.Text)' nije datum (npr. 01.12.2026)." 'err'; return }
    if (-not $do.Ok) { Set-Msg $ocStatus "Datum do: '$($akTo.Text)' nije datum (npr. 31.12.2026)." 'err'; return }
    $idf = Get-OIdentFilter $akIdent.Text
    if ($idf.Bad.Count -gt 0) { Set-Msg $ocStatus "Predugačak ident ili obrazac: $(@($idf.Bad) -join ', ')" 'err'; return }
    $kl = Get-AkcKlasPatterns $akKlas.Text
    if ($null -eq $od.Value -and -not $akBroj.Text.Trim() -and $idf.All.Count -eq 0 -and $kl.Count -eq 0) {
        Set-Msg $ocStatus $(if ([string]$akCmbPeriod.SelectedItem -eq $ODocPeriodAny) { 'Bilo kad: upiši artikal (ident), broj dokumenta ili klasifikaciju - bez toga bi se pretraživali svi dokumenti.' } else { 'Izaberi period ili upiši datum od (Opciono), broj dokumenta ili artikal - bez toga bi se pretraživali svi dokumenti.' }) 'err'
        return
    }
    $state.Akc.Conn = $conn
    $keep = Get-OKeep $akGridDoc 'Kljuc'
    $selKey = $state.Akc.Want
    Set-Busy $oWin $true
    Set-Msg $ocStatus 'Tražim dokumente...' 'muted'
    Flush-UI $oWin
    try {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $prm = @{
            '@izvor' = [int]$akCmbSrc.SelectedIndex
            '@od'    = (New-ODateParam $od.Value); '@do' = (New-ODateParam $do.Value)
            '@wh'    = (New-OXmlParam @($state.Akc.WhSel))
            '@ids'   = (New-OXmlParam @($idf.Exact)); '@idpat' = (New-OXmlParam @($idf.Pats)); '@klas' = (New-OXmlParam @($kl))
            '@kor'   = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 200; Value = (ConvertTo-OLike $akUser.Text) }
            '@broj'  = (New-OVarchar (ConvertTo-OLike $akBroj.Text) 60)
            '@pop'   = [int]$akCmbPop.SelectedIndex
            '@top'   = [int]$AkcTop
        }
        Invoke-OSql $conn $sqlAkcDocFind $prm 'table' 300
        $ds = $state.ORes
        $state.Akc.LogOk["$($conn.Server)|$($conn.Database)"] = [bool]$ds.Tables[0].Rows[0]['CerITTabele']
        $dt = $ds.Tables[1]
        foreach ($cn in @('Promjena', 'PopustSada')) { $dt.Columns[$cn].ReadOnly = $false; $dt.Columns[$cn].MaxLength = -1 }
        foreach ($r in $dt.Rows) {
            $r['Promjena'] = Get-AkcPromjena $r
            $r['PopustSada'] = Format-AkcRange $r['PopMin'] $r['PopMax'] ' %'
        }
        $dt.AcceptChanges()
        $more = Set-OTable $akGridDoc $dt 'Kljuc' $keep $AkcTop
        $state.Akc.Extra = $(if ($more) { "prikazano prvih $AkcTop - suzi filtere" } else { '' })
        Update-AkcDocCount
        $nN = @($dt.Select("Izvor = 'N'")).Count; $nC = $dt.Rows.Count - $nN
        $msg = "Pronađeno dokumenata: $($dt.Rows.Count)$(if ($more) { '+' })  (nivelacija: $nN, Cer IT: $nC)  ·  $([Math]::Round($sw.Elapsed.TotalSeconds, 1)) s"
        if (-not $state.Akc.LogOk["$($conn.Server)|$($conn.Database)"]) { $msg += "    |    Dokumenti Cer IT-a: na serveru jednom pokreni $AkcSetupFile." }
        Set-Msg $ocStatus $msg 'text'
        # izabrani dokument ostaje izabran (i stavke se osvjeze)
        $state.Akc.ItemsKey = ''
        $pick = $null
        if ($selKey) { foreach ($drv in $dt.DefaultView) { if ([string]$drv['Kljuc'] -eq $selKey) { $pick = $drv; break } } }
        if ($null -ne $pick) { $akGridDoc.SelectedItem = $pick; $akGridDoc.ScrollIntoView($pick) } else { $akGridDoc.SelectedItem = $null }
        Request-AkcItems
    }
    catch { Set-Msg $ocStatus ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $oWin $false }
}
function Update-AkcDocCount { Update-OCount $akGridDoc $akDocMaster $akCount 'dokumenata' $state.Akc.Extra }
function Clear-AkcFilters {
    $akIdent.Clear(); $akKlas.Clear(); $akUser.Clear(); $akBroj.Clear()
    $akCmbSrc.SelectedIndex = 0; $akCmbPop.SelectedIndex = 0
    if ($akPnlWh.Children.Count -gt 0) { Set-AkcWhAll $false } else { $state.Akc.WhSel.Clear(); Update-AkcWhText }
    if ($null -eq $akCmbPeriod.SelectedItem -or [string]$akCmbPeriod.SelectedItem -eq $ODocPeriodAny) {
        $s = [string]$state.IniSaved['Operacije/AkcijePeriod']
        $akCmbPeriod.SelectedItem = $(if ($ODocPeriods -contains $s -and $s -ne $ODocPeriodAny) { $s } else { 'Ovaj mjesec' })
    }
    if ([string]$akCmbPeriod.SelectedItem -eq 'Opciono') { $akFrom.Text = (Get-Date).AddDays(-30).ToString('dd.MM.yyyy'); $akTo.Text = (Get-Date).ToString('dd.MM.yyyy') }
    Set-AkcPeriod
}

# ---------- stavke izabranog dokumenta ----------
function Get-AkcSelectedDoc {
    $it = $akGridDoc.SelectedItem
    if ($it -is [System.Data.DataRowView]) { return $it }
    return $null
}
function Request-AkcItems {
    $d = Get-AkcSelectedDoc
    $state.Akc.Want = $(if ($null -ne $d) { [string]$d['Kljuc'] } else { '' })
    if ($state.OSqlUserRun -or $state.Akc.Loading) { return }    # poslije tekuceg upita se izbor provjerava ponovo
    Invoke-Later $oWin { Update-AkcItems }
}
function Update-AkcItems {
    if ($state.Akc.Loading -or $state.OSqlUserRun) { return }
    $state.Akc.Loading = $true
    try {
        for ($guard = 0; $guard -lt 5; $guard++) {
            $want = [string]$state.Akc.Want
            if ($want -eq $state.Akc.ItemsKey) { break }
            $d = Get-AkcSelectedDoc
            if (-not $want -or $null -eq $d -or [string]$d['Kljuc'] -ne $want) {
                $state.Akc.Doc = $null; $akGridItem.ItemsSource = $null; $state.Akc.ItemsKey = $want
                Update-OEmpty $akGridItem; Update-AkcItemsHeader
                if (-not $want) { break } else { continue }
            }
            $doc = @{ Kljuc = $want; Izvor = [string]$d['Izvor']; DocKey = ([string]$d['DocKey']).Trim(); AkcId = $d['AkcId']; Vrsta = [string]$d['Vrsta']
                      Broj = [string]$d['Broj']; Datum = $d['Datum']; Objekti = [string]$d['Objekti']; Vracen = [bool]$d['Vracen']; Korisnik = [string]$d['Korisnik'] }
            $prm = @{ '@izvor' = (New-OVarchar $doc.Izvor 1); '@key' = (New-OVarchar $(if ($doc.Izvor -eq 'N') { $doc.DocKey } else { '' }) 13)
                      '@id' = @{ Type = [System.Data.SqlDbType]::Int; Value = $(if ($doc.Izvor -eq 'C') { [int]$doc.AkcId } else { $null }) } }
            try {
                Invoke-OSql $state.Akc.Conn $sqlAkcDocItems $prm 'table' 120
                $dt = $null                                   # bez $( ): DataTable bi se razvio u redove
                if ($state.ORes.Tables.Count -gt 0) { $dt = $state.ORes.Tables[0] }
                if ($null -ne $dt) { [void](Set-OTable $akGridItem $dt 'Kljuc' $null 0) } else { $akGridItem.ItemsSource = $null; Update-OEmpty $akGridItem }
                foreach ($x in $state.Akc.ItemCols) { $x.Col.Visibility = $(if ($x.Src -eq $doc.Izvor) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }) }
                $state.Akc.Doc = $doc
            }
            catch { $state.Akc.Doc = $null; $akGridItem.ItemsSource = $null; Set-Msg $ocStatus ('Stavke dokumenta se ne mogu učitati: ' + $_.Exception.Message) 'err' }
            $state.Akc.ItemsKey = $want
            Update-AkcItemsHeader
        }
    }
    finally { $state.Akc.Loading = $false }
}
function Update-AkcItemsHeader {
    $doc = $state.Akc.Doc
    if ($null -eq $doc) {
        $akItemsTitle.Text = 'Stavke dokumenta'
        $akItemsInfo.Text = 'Klikni na dokument iznad.'
        foreach ($b in @($akBtnOpen, $akBtnRevert, $akBtnRemItems, $akBtnExpItems)) { $b.IsEnabled = $false }
        Show-Visible $akBtnOpen $true; Show-Visible $akBtnRevert $true
        return
    }
    $dat = $(if ($doc.Datum -is [DBNull]) { '' } elseif ($doc.Izvor -eq 'C') { ([datetime]$doc.Datum).ToString('dd.MM.yyyy HH:mm') } else { ([datetime]$doc.Datum).ToString('dd.MM.yyyy') })
    $akItemsTitle.Text = "$($doc.Vrsta) $($doc.Broj)   ·   $dat   ·   $($doc.Objekti)"
    $n = Get-ORowCount $akGridItem; $chk = Get-OCheckedCount $akGridItem
    $sa = 0; $v = $akGridItem.ItemsSource
    if ($v -is [System.Data.DataView]) { $sa = $v.Table.Select('PopustSada <> 0').Length }
    Update-OCount $akGridItem $akItemMaster $akItemsInfo 'stavki' ''          # stanje glavne kvacice; tekst ispod
    $akItemsInfo.Text = "Stavki: $n    |    Označeno: $chk    |    sa akcijskim popustom sada: $sa$(if ($doc.Korisnik) { "    |    korisnik: $($doc.Korisnik)" })"
    Show-Visible $akBtnOpen ($doc.Izvor -eq 'N')
    Show-Visible $akBtnRevert ($doc.Izvor -eq 'C')
    $akBtnOpen.IsEnabled = ($doc.Izvor -eq 'N')
    $akBtnRevert.IsEnabled = ($doc.Izvor -eq 'C' -and -not $doc.Vracen)
    $akBtnRevert.ToolTip = $(if ($doc.Vracen) { 'Ovaj dokument je već vraćen.' } else { 'Vraća kolonu Akcijski popust na stanje prije ovog dokumenta Cer IT-a (pregled prije upisa).' })
    $akBtnRemItems.IsEnabled = ($n -gt 0)
    $akBtnExpItems.IsEnabled = ($n -gt 0)
}
$akGridDoc.Add_SelectionChanged({ Request-AkcItems })
$akGridDoc.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $akGridDoc $e) { Update-AkcDocCount } })
$akDocMaster.Add_Click({ Set-OChecked $akGridDoc ((Get-OCheckedCount $akGridDoc) -ne (Get-ORowCount $akGridDoc)); Update-AkcDocCount })
$akGridItem.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $akGridItem $e) { Update-AkcItemsHeader } })
$akItemMaster.Add_Click({ Set-OChecked $akGridItem ((Get-OCheckedCount $akGridItem) -ne (Get-ORowCount $akGridItem)); Update-AkcItemsHeader })
# dvoklik na nivelaciju: prozor dokumenta (kao u Dokumentima); dvoklik na stavku: prozor artikla
$akGridDoc.Add_MouseDoubleClick({
    param($s, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
    if ([string]$row.Item['Izvor'] -ne 'N') { return }
    $e.Handled = $true
    $state.AkcOpen = ([string]$row.Item['DocKey']).Trim()
    Invoke-Later $oWin { Show-ODocument 'D' $state.AkcOpen $state.Akc.Conn $oWin }
})
$akGridItem.Add_MouseDoubleClick({
    param($s, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -eq $row -or $row.Item -isnot [System.Data.DataRowView]) { return }
    $id = ([string]$row.Item['Ident']).Trim()
    if (-not $id) { return }
    $e.Handled = $true
    $state.AkcArtOpen = $id
    Invoke-Later $oWin { Show-OArticle $state.AkcArtOpen 'D' $state.Akc.Conn $oWin }
})
$akBtnOpen.Add_Click({ $doc = $state.Akc.Doc; if ($null -ne $doc -and $doc.Izvor -eq 'N') { Show-ODocument 'D' $doc.DocKey $state.Akc.Conn $oWin } })
$akBtnRevert.Add_Click({ $doc = $state.Akc.Doc; if ($null -ne $doc -and $doc.Izvor -eq 'C') { [void](Invoke-AkcRevert ([int]$doc.AkcId) $oWin $ocStatus) } })
$akBtnRemItems.Add_Click({ Show-AkcRemove 'Items' })
$akBtnRem.Add_Click({ Show-AkcRemove '' })
Set-CerExportButton $oWin $akBtnExpItems { $doc = $state.Akc.Doc; Invoke-ExportGrid $akGridItem "Stavke $(if ($doc) { $doc.Broj })" $ocStatus $oWin $state.Akc.Conn } { $doc = $state.Akc.Doc; Export-GridPdf $akGridItem "Stavke $(if ($doc) { $doc.Broj })" $ocStatus $oWin }
if ($akBtnExpItems.Content -is [System.Windows.Controls.StackPanel] -and $akBtnExpItems.Content.Children.Count -gt 1) { $akBtnExpItems.Content.Children[1].Text = 'Izvoz stavki' }
$oWin.FindName('BtnFindAK').Add_Click({ Update-AkcDocs })
$oWin.FindName('BtnClearAK').Add_Click({ Clear-AkcFilters })

# ---------- pretraga: cijene po objektima ----------
function Update-OPrice {
    $conn = Get-OConn $ocStatus
    if (-not $conn) { return }
    Initialize-OPriceWh $conn
    $ids = New-Object System.Collections.ArrayList; $pat = $null
    foreach ($tk in ($ocIdent.Text -split '[,;\s]+')) {
        if (-not $tk) { continue }
        if ($tk.Contains('%')) { if (-not $pat) { $pat = ConvertTo-OPattern $tk } } else { [void]$ids.Add($tk) }
    }
    $od = ConvertTo-ODate $ocFrom.Text; $do = ConvertTo-ODate $ocTo.Text
    if (-not $od.Ok) { Set-Msg $ocStatus "Popust od: '$($ocFrom.Text)' nije datum (npr. 01.12.2026)." 'err'; return }
    if (-not $do.Ok) { Set-Msg $ocStatus "Popust do: '$($ocTo.Text)' nije datum (npr. 31.12.2026)." 'err'; return }
    $state.Prc.Conn = $conn
    $keep = Get-OKeep $ocGrid 'Kljuc'
    Set-Busy $oWin $true
    Set-Msg $ocStatus 'Tražim cijene...' 'muted'
    Flush-UI $oWin
    try {
        $sw = [Diagnostics.Stopwatch]::StartNew()
        $prm = @{
            '@ids'   = (New-OXmlParam @($ids)); '@idpat' = (New-OVarchar $pat 40)
            '@naziv' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 200; Value = (ConvertTo-OLike $ocName.Text) }
            '@wh'    = (New-OXmlParam @($state.Prc.WhSel))
            '@rab'   = [int]$ocCmbRab.SelectedIndex; '@pop' = [int]$ocCmbPop.SelectedIndex
            '@kor'   = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 200; Value = (ConvertTo-OLike $ocUser.Text) }
            '@od'    = (New-ODateParam $od.Value); '@do' = (New-ODateParam $do.Value)
            '@top'   = [int]$PrcTop
        }
        Invoke-OSql $conn $sqlOpPriceFind $prm 'table' 300
        $dt = $state.ORes.Tables[0]
        $more = Set-OTable $ocGrid $dt 'Kljuc' $keep $PrcTop
        $state.PrcExtra = $(if ($more) { "prikazano prvih $PrcTop - suzi filtere" } else { '' })
        Update-OPriceCount
        $msg = "Pronađeno cijena: $($dt.Rows.Count)$(if ($more) { "+ (prikazano prvih $PrcTop)" })  ·  $([Math]::Round($sw.Elapsed.TotalSeconds, 1)) s"
        if ($ids.Count -gt 0) {
            $found = @{}; foreach ($r in $dt.Rows) { $found[([string]$r['Ident']).Trim().ToUpper()] = $true }
            $miss = @($ids | Where-Object { -not $found.ContainsKey($_.ToUpper()) })
            if ($miss.Count -gt 0) { $msg += "    |    bez cijene ($($miss.Count)): " + ((@($miss | Select-Object -First 20)) -join ', ') }
        }
        Set-Msg $ocStatus $msg 'text'
    }
    catch { Set-Msg $ocStatus ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $oWin $false }
}
function Clear-OPriceFilters {
    Clear-CerColFilters $ocGrid                                   # 3.45.0: i filteri u zaglavlju kolona
    $ocIdent.Clear(); $ocName.Clear(); $ocUser.Clear(); $ocFrom.Clear(); $ocTo.Clear()
    $ocCmbRab.SelectedIndex = 0; $ocCmbPop.SelectedIndex = 0
    if ($ocPnlWh.Children.Count -gt 0) { Set-OPriceWhAll $false } else { $state.Prc.WhSel.Clear(); Update-OPriceWhText }
}
$oWin.FindName('BtnFindOC').Add_Click({ Update-OPrice })
$oWin.FindName('BtnClearOC').Add_Click({ Clear-OPriceFilters })
$ocGrid.Add_PreviewMouseLeftButtonDown({ param($s, $e) if (Invoke-OGridClick $ocGrid $e) { Update-OPriceCount } })
$ocMaster.Add_Click({ Set-OChecked $ocGrid ((Get-OCheckedCount $ocGrid) -ne (Get-ORowCount $ocGrid)); Update-OPriceCount })

# Pretraga / osvjezavanje u prikazu koji je izabran
function Invoke-AkcSearch { if ($state.Akc.View -eq 'C') { Update-OPrice } else { Update-AkcDocs } }
function Invoke-AkcRefresh {
    if ($state.Akc.View -eq 'C') { if ($null -ne $ocGrid.ItemsSource) { Update-OPrice } }
    elseif ($null -ne $akGridDoc.ItemsSource) { Update-AkcDocs }
}

# ---------- dokumenti Cer IT-a: da li tabele postoje (SETUP_-_Cer_IT_akcije.sql) ----------
function Test-AkcLog($conn, $statusTb) {
    $key = "$($conn.Server)|$($conn.Database)"
    if ($state.Akc.LogOk[$key] -eq $true) { return $true }
    try {
        Invoke-OSql $conn "SET NOCOUNT ON; SELECT CASE WHEN OBJECT_ID('dbo._CerIT_Akcije', 'U') IS NOT NULL AND OBJECT_ID('dbo._CerIT_AkcijeStavke', 'U') IS NOT NULL THEN 1 ELSE 0 END;" @{} 'scalar' 30
        $ok = ([int]$state.ORes -eq 1)
    } catch { Set-Msg $statusTb ('Provjera tabela nije uspjela: ' + $_.Exception.Message) 'err'; return $false }
    $state.Akc.LogOk[$key] = $ok
    if (-not $ok) {
        Set-Msg $statusTb "Na serveru jednom pokreni $AkcSetupFile (u bazi '$($conn.Database)'): svaki uvoz i uklanjanje akcija se upisuje kao dokument, da bi se mogao vratiti. Do tada uvoz i uklanjanje nisu dozvoljeni." 'err'
    }
    return $ok
}

# ---------- vracanje dokumenta Cer IT-a na stanje prije njega ----------
# Vraca $true ako je nesto vraceno. Vracaju se samo cijene koje od tog dokumenta niko nije mijenjao.
function Invoke-AkcRevert([int]$id, $owner, $statusTb, $conn = $null) {
    if ($null -eq $conn) { $conn = $state.Akc.Conn }
    if ($null -eq $conn) { $conn = Get-OConn $statusTb; if (-not $conn) { return $false } }
    if (-not (Test-AkcLog $conn $statusTb)) { return $false }
    $who = New-CerNText $WinUser 128
    $login = New-OVarchar (([string]$LoginUser) -replace '^.*\\', '') 128
    try {
        Invoke-OSql $conn $sqlAkcRevert @{ '@id' = (New-CerIntP $id); '@upis' = 0; '@login' = $login; '@korisnik' = $who } 'table' 300
        $p = $state.ORes.Tables[0].Rows[0]
    } catch { Set-Msg $statusTb ('Pregled vraćanja nije uspio: ' + $_.Exception.Message) 'err'; return $false }
    if (-not [bool]$p['Postoji']) { Set-Msg $statusTb ("Ne može se vratiti: $($p['Greska'])." ) 'err'; return $false }
    $int = { param($v) if ($v -is [DBNull] -or $null -eq $v) { 0 } else { [int]$v } }
    $uk = & $int $p['Ukupno']; $vr = & $int $p['Vraca']; $iz = & $int $p['Izmijenjeno']; $nc = & $int $p['NemaCijene']
    if ($vr -eq 0) {
        Set-Msg $statusTb ("Dokument CI-$id ($($p['Vrsta'])): ništa se ne može vratiti - od $uk cijena " +
                           $(if ($iz) { "$iz je u međuvremenu mijenjano" } else { '' }) + $(if ($iz -and $nc) { ', ' } else { '' }) + $(if ($nc) { "$nc više nema u objektu" } else { '' }) + '.') 'err'
        return $false
    }
    $ex = $(if ($p['PrimjeriIzmijenjenih'] -is [DBNull]) { '' } else { [string]$p['PrimjeriIzmijenjenih'] })
    $msg = "Vratiti dokument CI-$id ($($p['Vrsta'])) na stanje prije njega $(Get-OWhere $conn)?`r`n`r`n" +
           "Vraća se: $vr od $uk cijena (popust, period i cijene sa popustom kakve su bile prije).`r`n" +
           $(if ($iz) { "Preskače se $iz - njihov akcijski popust je mijenjan poslije ovog dokumenta (u Pantheonu ili drugim dokumentom)$(if ($ex) { ": $ex$(if ($iz -gt 12) { ', ...' })" }).`r`n" } else { '' }) +
           $(if ($nc) { "Bez cijene u objektu: $nc.`r`n" } else { '' }) +
           "`r`nCijena 3 i ostale cijene se ne mijenjaju. Vraćanje se upisuje kao novi dokument (Vraćanje), pa se i ono može vratiti."
    if (-not (Show-Confirm $owner 'Vrati dokument akcija' $msg 'Vrati' $true)) { return $false }
    Set-Busy $owner $true
    try {
        Invoke-OSql $conn $sqlAkcRevert @{ '@id' = (New-CerIntP $id); '@upis' = 1; '@login' = $login; '@korisnik' = $who } 'table' 600
        $r = $state.ORes.Tables[0].Rows[0]
        if (-not [bool]$r['Postoji']) { Set-Msg $statusTb ("Nije vraćeno: $($r['Greska'])." ) 'err'; return $false }
        $n = & $int $r['Vraceno']; $sk = & $int $r['Preskoceno']; $c3 = & $int $r['Cijena3Vraceno']
        $newId = $r['DokumentId']; $logErr = $(if ($r['GreskaDnevnika'] -is [DBNull]) { '' } else { [string]$r['GreskaDnevnika'] })
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Akcije: vracen dokument CI-$id -> $n cijena, preskoceno $sk" +
                        $(if ($newId -isnot [DBNull]) { "; dokument CI-$newId" } else { "; dokument vracanja NIJE upisan: $logErr" }) + $(if ($c3) { "; Cijena 3 vracena na $c3" } else { '' }))
        $txt = "Vraćen dokument CI-$id`: $n cijena$(if ($sk) { " (preskočeno $sk - mijenjane poslije)" })$(if ($newId -isnot [DBNull]) { " · dokument CI-$newId" })."
        if ($logErr) { $txt += "  PAŽNJA: dokument vraćanja nije upisan ($logErr)." }
        if ($c3) { $txt += "  Cijena 3 je kod $c3 cijena promijenjena sa strane (triger?) i odmah vraćena." }
        Set-Msg $statusTb $txt $(if ($logErr) { 'warn' } else { 'ok' })
        Invoke-AkcRefresh
        return $true
    }
    catch {
        Write-AuditLog "OPER    [$($conn.Server) / $($conn.Database)]  Akcije: vracanje CI-$id NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $statusTb ('Greška, ništa nije vraćeno: ' + $_.Exception.Message) 'err'
        return $false
    }
    finally { Set-Busy $owner $false }
}

# ---------- uklanjanje akcijskih popusta ----------
$AkcRmCols = @(
    @{ Path = 'Ident';         Head = 'Ident';          W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';         Head = 'Naziv';          W = 2.2; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Klasifikacija'; Head = 'Klasifikacija';  W = 0.9; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Objekat';       Head = 'Objekat';        W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Popust';        Head = 'Popust %';       W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'PopustOd';      Head = 'Od';             W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'PopustDo';      Head = 'Do';             W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'StanjePopusta'; Head = 'Stanje';         W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'MpSaPdv';       Head = 'MP sa PDV';      W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'SaPopustom';    Head = 'Sa popustom';    W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'Cijena3';       Head = 'Cijena 3';       W = 0.6; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' }
)
# $preMode: 'Items' = iz zaglavlja stavki; inace se bira prema oznacenom (dokumenti, stavke / cijene, identi)
function Show-AkcRemove([string]$preMode) {
    $conn = $(if ($state.Akc.View -eq 'C' -and $null -ne $state.Prc.Conn) { $state.Prc.Conn } elseif ($null -ne $state.Akc.Conn) { $state.Akc.Conn } else { Get-OConn $ocStatus })
    if (-not $conn) { return }
    if (-not (Test-AkcLog $conn $ocStatus)) { return }
    Initialize-OPriceWh $conn
    # oznaceni dokumenti (samo u prikazu Dokumenti) i oznacene stavke dokumenta / oznacene cijene
    $docN = New-Object System.Collections.ArrayList; $docC = New-Object System.Collections.ArrayList
    $pairs = New-Object System.Collections.ArrayList; $seen = @{}
    if ($state.Akc.View -ne 'C') {
        foreach ($r in (Get-OChecked $akGridDoc)) { if ([string]$r['Izvor'] -eq 'N') { [void]$docN.Add(([string]$r['DocKey']).Trim()) } else { [void]$docC.Add([int]$r['AkcId']) } }
        $pairSrc = Get-OChecked $akGridItem
        $pairLabel = 'Označenim stavkama dokumenta'
    } else {
        $pairSrc = Get-OChecked $ocGrid
        $pairLabel = 'Označenim cijenama (tabela cijena po objektima)'
    }
    foreach ($r in $pairSrc) {
        $k = ([string]$r['Ident']).Trim() + '|' + ([string]$r['Objekat']).Trim()
        if ($seen.ContainsKey($k)) { continue }
        $seen[$k] = $true
        [void]$pairs.Add([ordered]@{ Ident = ([string]$r['Ident']).Trim(); Objekat = ([string]$r['Objekat']).Trim() })
    }
    $nDocs = $docN.Count + $docC.Count
    $w = New-WpfWindow $akcRmXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $oWin)
    $a = @{ Win = $w; Conn = $conn; DocN = $docN; DocC = $docC; Pairs = $pairs; Sig = ''; Count = 0; Applied = $false; Result = ''; Ok = $true }
    foreach ($n in @('RmModeDocs', 'RmModeItems', 'RmModeIdents', 'RmModeKlas', 'RmModeExp', 'RmIdents', 'RmKlas', 'RmOnlyExp', 'RmWh', 'RmWhAll', 'RmWhNone', 'RmWhHint',
                     'RmCrit', 'RmPreview', 'RmSum', 'RmGrid', 'RmMsg', 'RmApply')) { $a[$n] = $w.FindName($n) }
    $state.AkcRm = $a
    foreach ($c in $AkcRmCols) { [void]$a.RmGrid.Columns.Add((New-TextColumn $c $w)) }
    $a.RmModeDocs.Content = "Artiklima iz označenih dokumenata ($nDocs$(if ($nDocs) { ": nivelacija $($docN.Count), Cer IT $($docC.Count)" }))"
    $a.RmModeItems.Content = "$pairLabel ($($pairs.Count))"
    $a.RmModeDocs.IsEnabled = ($nDocs -gt 0); $a.RmModeItems.IsEnabled = ($pairs.Count -gt 0)
    foreach ($wh in $state.Prc.Wh) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = $wh.Objekat; $cb.Tag = $wh.Objekat
        $cb.Margin = New-Object System.Windows.Thickness(0, 0, 16, 6)
        $cb.Add_Click({ Reset-AkcRmPreview })
        [void]$a.RmWh.Children.Add($cb)
    }
    $a.RmWhAll.Add_Click({ foreach ($cb in $state.AkcRm.RmWh.Children) { $cb.IsChecked = $true }; Reset-AkcRmPreview })
    $a.RmWhNone.Add_Click({ foreach ($cb in $state.AkcRm.RmWh.Children) { $cb.IsChecked = $false }; Reset-AkcRmPreview })
    # pocetni kriterijum
    if ($preMode -eq 'Items' -and $pairs.Count -gt 0) { $a.RmModeItems.IsChecked = $true }
    elseif ($nDocs -gt 0) { $a.RmModeDocs.IsChecked = $true }
    elseif ($pairs.Count -gt 0) { $a.RmModeItems.IsChecked = $true }
    else { $a.RmModeIdents.IsChecked = $true }
    foreach ($rb in @($a.RmModeDocs, $a.RmModeItems, $a.RmModeIdents, $a.RmModeKlas, $a.RmModeExp)) { $rb.Add_Checked({ Reset-AkcRmPreview }) }
    $a.RmOnlyExp.Add_Click({ Reset-AkcRmPreview })
    $a.RmIdents.Add_TextChanged({ if ($state.AkcRm.RmIdents.Text.Trim()) { $state.AkcRm.RmModeIdents.IsChecked = $true }; Reset-AkcRmPreview })
    $a.RmKlas.Add_TextChanged({ if ($state.AkcRm.RmKlas.Text.Trim()) { $state.AkcRm.RmModeKlas.IsChecked = $true }; Reset-AkcRmPreview })
    $a.RmPreview.Add_Click({ Update-AkcRmPreview })
    $a.RmApply.Add_Click({ Invoke-AkcRmApply })
    Reset-AkcRmPreview
    if ($a.RmModeDocs.IsChecked -or $a.RmModeItems.IsChecked) { Invoke-Later $w { Update-AkcRmPreview } }
    [void]$w.ShowDialog()
    $state.AkcRm = $null
    if ($a.Applied) { Invoke-AkcRefresh; Set-Msg $ocStatus $a.Result $(if ($a.Ok) { 'ok' } else { 'warn' }) }
}
function Get-AkcRmMode {
    $a = $state.AkcRm
    if ($a.RmModeDocs.IsChecked) { return 'Docs' }
    if ($a.RmModeItems.IsChecked) { return 'Items' }
    if ($a.RmModeKlas.IsChecked) { return 'Klas' }
    if ($a.RmModeExp.IsChecked) { return 'Exp' }
    return 'Idents'
}
function Get-AkcRmWh { return @($state.AkcRm.RmWh.Children | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag }) }
# Kriterijum -> parametri upita, opis (za potvrdu i dokument) i potpis (pregled mora odgovarati upisu)
function Get-AkcRmCriteria {
    $a = $state.AkcRm
    $mode = Get-AkcRmMode
    $wh = Get-AkcRmWh
    $onlyExp = ($mode -eq 'Exp' -or $a.RmOnlyExp.IsChecked -eq $true)
    $r = @{ Mode = $mode; Ok = $true; Err = ''; Opis = ''; Prm = $null; Sig = '' }
    $ids = $null; $kl = $null
    switch ($mode) {
        'Docs'   { $m = 1; $r.Opis = "dokumenti: $(@(@($a.DocN) + @($a.DocC | ForEach-Object { "CI-$_" })) -join ', ')" }
        'Items'  { $m = 1; $r.Opis = "označene stavke ($($a.Pairs.Count))" }
        'Idents' {
            $m = 2; $ids = Get-OIdentFilter $a.RmIdents.Text
            if ($ids.Bad.Count -gt 0) { $r.Ok = $false; $r.Err = "Predugačak ident ili obrazac: $(@($ids.Bad) -join ', ')" }
            elseif ($ids.All.Count -eq 0) { $r.Ok = $false; $r.Err = 'Upiši bar jedan ident (ili obrazac sa %).' }
            $r.Opis = "identi: $(@($ids.All | Select-Object -First 30) -join ', ')$(if ($ids.All.Count -gt 30) { ', ...' })"
        }
        'Klas'   {
            $m = 3; $kl = Get-AkcKlasPatterns $a.RmKlas.Text
            if ($kl.Count -eq 0) { $r.Ok = $false; $r.Err = 'Upiši bar jednu klasifikaciju (npr. P09%).' }
            $r.Opis = "klasifikacije: $((Get-OList $a.RmKlas.Text) -join ', ')"
        }
        'Exp'    { $m = 4; $r.Opis = 'svi istekli popusti' }
    }
    if ($onlyExp -and $mode -ne 'Exp') { $r.Opis += ', samo istekli' }
    if ($wh.Count -gt 0) { $r.Opis += "; objekti: $($wh -join ', ')" }
    $pairsXml = $(if ($mode -eq 'Items') { ConvertTo-CerXml $a.Pairs @('Ident', 'Objekat') } else { '<r/>' })
    $r.Prm = @{
        '@mode'  = [int]$m
        '@docN'  = (New-OXmlParam $(if ($mode -eq 'Docs') { @($a.DocN) } else { @() }))
        '@docC'  = (New-OXmlParam $(if ($mode -eq 'Docs') { @($a.DocC) } else { @() }))
        '@pairs' = @{ Type = [System.Data.SqlDbType]::Xml; Value = $pairsXml }
        '@ids'   = (New-OXmlParam $(if ($null -ne $ids) { @($ids.Exact) } else { @() }))
        '@idpat' = (New-OXmlParam $(if ($null -ne $ids) { @($ids.Pats) } else { @() }))
        '@klas'  = (New-OXmlParam $(if ($null -ne $kl) { @($kl) } else { @() }))
        '@wh'    = (New-OXmlParam @($wh))
        '@samoIstekli' = [int]$(if ($onlyExp) { 1 } else { 0 })
    }
    $r.Sig = "$mode|$onlyExp|$($wh -join ',')|$($a.RmIdents.Text)|$($a.RmKlas.Text)"
    $a.RmCrit.Text = "Kriterijum: $($r.Opis)$(if ($wh.Count -eq 0 -and $mode -notin @('Docs', 'Items')) { '; svi objekti' })"
    return $r
}
function Reset-AkcRmPreview {
    $a = $state.AkcRm
    if ($null -eq $a) { return }
    $a.Sig = ''; $a.Count = 0; $a.RmGrid.ItemsSource = $null; $a.RmApply.IsEnabled = $false
    Set-Msg $a.RmSum '' 'muted'
    $mode = Get-AkcRmMode
    $a.RmOnlyExp.IsEnabled = ($mode -ne 'Exp')
    $a.RmWhHint.Text = $(if ($mode -in @('Docs', 'Items')) { 'Bez izbora = objekti iz dokumenta / stavki. Izbor objekata ih dodatno sužava.' } else { 'Bez izbora = svi objekti.' })
    [void](Get-AkcRmCriteria)
    Set-Msg $a.RmMsg 'Klikni Pregled cijena: vidiš svaku cijenu kojoj se uklanja popust, pa Ukloni popuste.' 'muted'
}
function Update-AkcRmPreview {
    $a = $state.AkcRm
    $cr = Get-AkcRmCriteria
    if (-not $cr.Ok) { Set-Msg $a.RmMsg $cr.Err 'err'; return }
    $prm = $cr.Prm
    $prm['@upis'] = 0; $prm['@top'] = [int]$AkcRmTop
    $prm['@login'] = (New-OVarchar '' 128); $prm['@korisnik'] = (New-CerNText '' 128); $prm['@opis'] = (New-CerNText '' 500)
    Set-Busy $a.Win $true
    try {
        Invoke-OSql $a.Conn $sqlAkcRemove $prm 'table' 600
        $s = $state.ORes.Tables[0].Rows[0]; $dt = $state.ORes.Tables[1]
        $int = { param($v) if ($v -is [DBNull] -or $null -eq $v) { 0 } else { [int]$v } }
        $a.Count = & $int $s['Ukupno']
        $a.RmGrid.ItemsSource = $dt.DefaultView
        $a.Sig = $cr.Sig
        Set-Msg $a.RmSum ("Za uklanjanje: $($a.Count) cijena ($(& $int $s['Artikala']) artikala, $(& $int $s['Objekata']) objekata)" +
                          "    ·    popust važi danas: $(& $int $s['VaziDanas'])    ·    istekao: $(& $int $s['Istekao'])" +
                          $(if ($a.Count -gt $dt.Rows.Count) { "    ·    prikazano prvih $($dt.Rows.Count)" } else { '' })) $(if ($a.Count -gt 0) { 'text' } else { 'muted' })
        $a.RmApply.IsEnabled = ($a.Count -gt 0)
        Set-Msg $a.RmMsg $(if ($a.Count -gt 0) { "Provjeri cijene, pa Ukloni popuste ($(Get-OWhere $a.Conn))." } else { 'Nema cijena sa akcijskim popustom za ovaj kriterijum.' }) 'muted'
    }
    catch { Set-Msg $a.RmMsg ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $a.Win $false }
}
function Invoke-AkcRmApply {
    $a = $state.AkcRm
    $cr = Get-AkcRmCriteria
    if (-not $cr.Ok) { Set-Msg $a.RmMsg $cr.Err 'err'; return }
    if ($a.Count -le 0 -or $cr.Sig -ne $a.Sig) { Set-Msg $a.RmMsg 'Kriterijum je promijenjen - prvo ponovo Pregled cijena.' 'err'; $a.RmApply.IsEnabled = $false; return }
    $lines = @($a.RmGrid.ItemsSource | Select-Object -First 200 | ForEach-Object {
        "{0}  {1}:  {2:0.##}%   {3} - {4}" -f ([string]$_['Ident']).Trim(), ([string]$_['Objekat']).Trim(), $(if ($_['Popust'] -is [DBNull]) { 0 } else { $_['Popust'] }),
            $(if ($_['PopustOd'] -is [DBNull]) { '-' } else { ([datetime]$_['PopustOd']).ToString('dd.MM.yyyy') }), $(if ($_['PopustDo'] -is [DBNull]) { '-' } else { ([datetime]$_['PopustDo']).ToString('dd.MM.yyyy') }) })
    $msg = "Ukloniti akcijski popust na $($a.Count) cijena $(Get-OWhere $a.Conn)?`r`n`r`nKriterijum: $($cr.Opis)`r`n`r`n" + (Format-OList $lines 14 $a.Count) +
           "`r`n`r`nKolona Akcijski popust postaje prazna (popust 0, od i do prazni). Cijene, cijene sa popustom i Cijena 3 se ne mijenjaju.`r`nUklanjanje se upisuje kao dokument Cer IT-a i može se vratiti."
    if (-not (Show-Confirm $a.Win 'Uklanjanje akcijskih popusta' $msg 'Ukloni popuste' $true)) { return }
    $prm = $cr.Prm
    $prm['@upis'] = 1; $prm['@top'] = 0
    $prm['@login'] = (New-OVarchar (([string]$LoginUser) -replace '^.*\\', '') 128)
    $prm['@korisnik'] = (New-CerNText $WinUser 128)
    $prm['@opis'] = (New-CerNText (Get-CerCut $cr.Opis 500) 500)
    Set-Busy $a.Win $true
    try {
        Invoke-OSql $a.Conn $sqlAkcRemove $prm 'table' 900
        $s = $state.ORes.Tables[0].Rows[0]; $old = $state.ORes.Tables[1]
        $n = [int]$s['Uklonjeno']; $docId = $s['DokumentId']
        $logErr = $(if ($s['GreskaDnevnika'] -is [DBNull]) { '' } else { [string]$s['GreskaDnevnika'] })
        $c3 = [int]$s['Cijena3Vraceno']; $c3o = [int]$s['Cijena3Ostalo']
        $file = ''
        if ($docId -is [DBNull] -and $old.Rows.Count -gt 0) { $file = Save-AkcBackup @{ Conn = $a.Conn; File = "uklanjanje: $($cr.Opis)" } $old @(Get-AkcRmWh) }
        Write-AuditLog ("OPER    [$($a.Conn.Server) / $($a.Conn.Database)]  Akcije: uklonjen popust na $n cijena ($($cr.Opis))" +
                        $(if ($docId -isnot [DBNull]) { "; dokument CI-$docId" } else { "; dokument NIJE upisan ($logErr), prethodne vrijednosti: $file" }) +
                        $(if ($c3) { "; Cijena 3 vracena na $c3" } else { '' }))
        $txt = "Uklonjen akcijski popust: $n cijena$(if ($docId -isnot [DBNull]) { " · dokument CI-$docId (može se vratiti)" })."
        if ($logErr) { $txt += "  PAŽNJA: dokument nije upisan ($logErr); prethodne vrijednosti su sačuvane u $file." }
        if ($c3) { $txt += "  Cijena 3 je kod $c3 cijena promijenjena sa strane (triger?) i odmah vraćena$(if ($c3o) { "; kod $c3o je i dalje drugačija - provjeri u Pantheonu" })." }
        $a.Applied = $true; $a.Ok = (-not $logErr -and -not $c3o); $a.Result = $txt
        $a.Win.Close()
    }
    catch {
        Write-AuditLog "OPER    [$($a.Conn.Server) / $($a.Conn.Database)]  Akcije: uklanjanje ($($cr.Opis)) NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $a.RmMsg ('Greška, ništa nije upisano: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $a.Win $false }
}

# ---------- Excel za uvoz akcija: citanje i provjera ----------
# Popust: broj (zarez ili tacka, znak % se ignorise), 0 - 100. Datum: Excel datum (serijski broj) ili tekst dd.MM.yyyy.
# Citaju se SAMO kolone A - D; ostale (npr. Cijena 3) se ne citaju i nikad ne upisuju.
function ConvertTo-AkcNumber([string]$s) {
    $t = ($s -replace '%', '' -replace '\s', '').Replace(',', '.')
    if (-not $t) { return $null }
    $d = [decimal]0
    if ([decimal]::TryParse($t, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$d)) { return [decimal]::Round($d, 4) }
    return $null
}
function ConvertTo-AkcDate([string]$s) {
    $t = $s.Trim()
    if (-not $t) { return $null }
    $n = 0.0
    if ([double]::TryParse($t, [Globalization.NumberStyles]::Float, [Globalization.CultureInfo]::InvariantCulture, [ref]$n)) {
        if ($n -ge 20000 -and $n -le 80000) { return [DateTime]::FromOADate([Math]::Floor($n)).Date }      # Excel datum (1954 - 2119)
        return $null
    }
    $r = ConvertTo-ODate $t
    if ($r.Ok -and $null -ne $r.Value) { return ([datetime]$r.Value).Date }
    return $null
}
function ConvertFrom-AkcRows($rows) {
    $res = @{ Items = (New-Object System.Collections.ArrayList); Err = (New-Object System.Collections.ArrayList); Header = $false; ExtraCols = $false }
    $seen = @{}
    for ($r = 0; $r -lt $rows.Count; $r++) {
        $row = $rows[$r]; $line = $r + 1
        for ($ci = 4; $ci -lt $row.Count; $ci++) { if ((Get-CerCell $row $ci) -ne '') { $res.ExtraCols = $true; break } }
        $id = (Get-CerCell $row 0).Trim(); $ps = (Get-CerCell $row 1).Trim(); $os = (Get-CerCell $row 2).Trim(); $ds = (Get-CerCell $row 3).Trim()
        if (-not $id -and -not $ps -and -not $os -and -not $ds) { continue }
        $p = ConvertTo-AkcNumber $ps; $od = ConvertTo-AkcDate $os; $do = ConvertTo-AkcDate $ds
        if ($res.Items.Count -eq 0 -and $res.Err.Count -eq 0 -and -not $res.Header -and $null -eq $p -and $null -eq $od -and $null -eq $do) { $res.Header = $true; continue }   # zaglavlje
        $e = @()
        if (-not $id) { $e += 'nema identa' } elseif ($id.Length -gt 16) { $e += "ident '$id' je duži od 16 znakova" }
        if ($null -eq $p) { $e += "popust '$ps' nije broj" } elseif ($p -lt 0 -or $p -gt 100) { $e += "popust $p nije između 0 i 100" }
        if ($null -eq $od) { $e += "datum od '$os' nije datum" }
        if ($null -eq $do) { $e += "datum do '$ds' nije datum" }
        if ($null -ne $od -and $null -ne $do -and $do -lt $od) { $e += "datum do ($($do.ToString('dd.MM.yyyy'))) je prije datuma od ($($od.ToString('dd.MM.yyyy')))" }
        if ($e.Count -gt 0) { [void]$res.Err.Add("red ${line}: " + ($e -join '; ')); continue }
        $k = $id.ToUpperInvariant()
        if ($seen.ContainsKey($k)) { [void]$res.Err.Add("red ${line}: ident $id se ponavlja (uzet je red $($seen[$k]))"); continue }
        $seen[$k] = $line
        [void]$res.Items.Add([ordered]@{ Ident = $id; Popust = $p; Od = $od; Do = $do; Red = $line })
    }
    return $res
}

# ---------- sablon za uvoz akcija ----------
function Write-AkcTemplateXlsx([string]$path) {
    $cols = @(
        @{ H = 'Ident';    W = 18; F = 'text'; D = 'Šifra artikla (tHE_SetItem.acIdent), npr. 410228' },
        @{ H = 'Popust %'; W = 12; F = 'num';  D = 'Samo broj, 0 - 100 (npr. 15 ili 12,5). 0 = bez popusta.' },
        @{ H = 'Datum od'; W = 14; F = 'date'; D = 'Prvi dan popusta (adDiscountBegin)' },
        @{ H = 'Datum do'; W = 14; F = 'date'; D = 'Zadnji dan popusta (adDiscountEnd), ne prije datuma od' })
    $v = '<dataValidation type="decimal" operator="between" allowBlank="1" showErrorMessage="1" errorTitle="Popust" error="Popust je broj od 0 do 100." sqref="B2:B10000"><formula1>0</formula1><formula2>100</formula2></dataValidation>' +
         '<dataValidation type="date" operator="greaterThan" allowBlank="1" showErrorMessage="1" errorTitle="Datum" error="Upiši datum (npr. 01.12.2026)." sqref="C2:D10000"><formula1>1</formula1></dataValidation>'
    Write-CerTemplateXlsx $path 'Akcije' $cols $v 'Uvoz akcijskih popusta u Cer IT' 'Popuni list Akcije (od 2. reda) i uvezi ga: Cer IT - Operacije - Cijene i akcije - Uvezi akcije iz Excela.' @(
        '• Isti raspored kao kod uvoza akcija u Pantheon: A ident, B popust %, C datum od, D datum do. Prvi red je zaglavlje.',
        '• Kolone iza D se ne čitaju: Cijena 3 i ostale cijene se uvozom akcija nikad ne mijenjaju.',
        '• Objekte (skladišta) biraš u Cer IT-u pri uvozu; popust se upisuje na postojeće cijene tih objekata.',
        '• Prije upisa vidiš svaku izmjenu (staro -> novo); artikal bez cijene u objektu se preskače.',
        '• Uvoz se upisuje kao dokument Cer IT-a (Cijene i akcije - Dokumenti) i može se vratiti na stanje prije.')
}
function Save-AkcTemplate($owner, $statusTb) { Save-CerTemplate $owner $statusTb 'Akcije - šablon za uvoz.xlsx' 'Sačuvaj šablon za uvoz akcija' { param($p) Write-AkcTemplateXlsx $p } 'Popuni ga, pa Uvezi akcije iz Excela.' }

# ---------- prozor za uvoz ----------
$AkcPrevCols = @(
    @{ Path = 'Ident';         Head = 'Ident';           W = 0.8; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Naziv';         Head = 'Naziv';           W = 2.0; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Objekat';       Head = 'Objekat';         W = 1.2; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'Stanje';        Head = 'Stanje';          W = 1.1; Cell = 'CellLeft';   Hdr = 'HdrLeft' },
    @{ Path = 'PopustStaro';   Head = 'Popust sada';     W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'PopustNovo';    Head = 'Popust novi';     W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'OdStaro';       Head = 'Od sada';         W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'OdNovo';        Head = 'Od novo';         W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'DoStaro';       Head = 'Do sada';         W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'DoNovo';        Head = 'Do novo';         W = 0.7; Cell = 'CellCenter'; Hdr = 'HdrCenter'; Fmt = 'dd.MM.yyyy' },
    @{ Path = 'MpSaPdv';       Head = 'MP sa PDV';       W = 0.7; Cell = 'CellRight';  Hdr = 'HdrRight';  Fmt = 'N2' },
    @{ Path = 'CijenaPopustStaro'; Head = 'Sa popustom sada'; W = 0.8; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'CijenaPopustNovo';  Head = 'Sa popustom novo'; W = 0.8; Cell = 'CellRight'; Hdr = 'HdrRight'; Fmt = 'N2' },
    @{ Path = 'Cijena3';       Head = 'Cijena 3 (ostaje)'; W = 0.8; Cell = 'CellRight'; Hdr = 'HdrRight';  Fmt = 'N2' }
)
function Show-AkcImport {
    $conn = Get-OConn $ocStatus
    if (-not $conn) { return }
    if (-not (Test-AkcLog $conn $ocStatus)) { return }
    Initialize-OPriceWh $conn
    if ($null -eq $state.Prc.Wh -or $state.Prc.Wh.Count -eq 0) { Set-Msg $ocStatus 'Nema objekata sa cijenama u ovoj bazi.' 'err'; return }
    $w = New-WpfWindow $akcXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $oWin)
    $a = @{ Win = $w; Conn = $conn; Items = $null; File = ''; Prev = $null; Applied = $false; Result = ''; Ok = $true }
    foreach ($n in @('AkFile', 'AkBrowse', 'AkTpl', 'AkParse', 'AkErrors', 'AkWh', 'AkWhAll', 'AkWhNone', 'AkRecalc', 'AkPreview', 'AkGrid', 'AkSum', 'AkMsg', 'AkUndo', 'AkApply')) { $a[$n] = $w.FindName($n) }
    $state.AkcDlg = $a
    $a.AkGrid.AutoGenerateColumns = $false; $a.AkGrid.IsReadOnly = $true
    foreach ($c in $AkcPrevCols) { [void]$a.AkGrid.Columns.Add((New-TextColumn $c $w)) }
    $initWh = $state.Akc.WhSel                                     # pocetno: objekti izabrani u filteru (bez $( ) - skup bi se razvio)
    if ($state.Akc.View -eq 'C') { $initWh = $state.Prc.WhSel }
    foreach ($wh in $state.Prc.Wh) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = "{0}   ({1:N0})" -f $wh.Objekat, $wh.Artikala; $cb.Tag = $wh.Objekat
        $cb.Margin = New-Object System.Windows.Thickness(0, 0, 18, 6)
        $cb.IsChecked = $initWh.Contains($wh.Objekat)
        $cb.Add_Click({ Reset-AkcPreview })
        [void]$a.AkWh.Children.Add($cb)
    }
    $a.AkWhAll.Add_Click({ foreach ($cb in $state.AkcDlg.AkWh.Children) { $cb.IsChecked = $true }; Reset-AkcPreview })
    $a.AkWhNone.Add_Click({ foreach ($cb in $state.AkcDlg.AkWh.Children) { $cb.IsChecked = $false }; Reset-AkcPreview })
    $a.AkRecalc.Add_Click({ Reset-AkcPreview })
    $a.AkBrowse.Add_Click({ Select-AkcFile })
    $a.AkTpl.Add_Click({ Save-AkcTemplate $state.AkcDlg.Win $state.AkcDlg.AkMsg })
    $a.AkPreview.Add_Click({ Update-AkcPreview })
    $a.AkApply.Add_Click({ Invoke-AkcApply })
    $a.AkUndo.Add_Click({ Invoke-AkcRestore })
    Set-Msg $a.AkParse 'Izaberi Excel fajl sa akcijama (A ident, B popust %, C datum od, D datum do).' 'muted'
    Set-Msg $a.AkSum '' 'muted'
    [void]$w.ShowDialog()
    $state.AkcDlg = $null
    if ($a.Applied) { Invoke-AkcRefresh; Set-Msg $ocStatus $a.Result $(if ($a.Ok) { 'ok' } else { 'warn' }) }
}
function Get-AkcWh { return @($state.AkcDlg.AkWh.Children | Where-Object { $_.IsChecked -eq $true } | ForEach-Object { [string]$_.Tag }) }
function Reset-AkcPreview {
    $a = $state.AkcDlg
    $a.Prev = $null; $a.AkGrid.ItemsSource = $null; $a.AkApply.IsEnabled = $false
    Set-Msg $a.AkSum '' 'muted'
}
function Select-AkcFile {
    $a = $state.AkcDlg
    $ofd = New-Object Microsoft.Win32.OpenFileDialog
    $ofd.Filter = 'Excel (*.xlsx)|*.xlsx'; $ofd.Title = 'Excel sa akcijama'
    if (-not $ofd.ShowDialog($a.Win)) { return }
    try { $x = Read-XlsxRows $ofd.FileName } catch { Set-Msg $a.AkParse ('Excel se ne može pročitati: ' + $_.Exception.Message) 'err'; return }
    $res = ConvertFrom-AkcRows $x.Rows
    $a.File = $ofd.FileName; $a.AkFile.Text = $ofd.FileName; $a.Items = $res.Items
    Reset-AkcPreview
    $txt = "List $($x.Name): ispravnih redova $($res.Items.Count)$(if ($res.Err.Count) { ", sa greškom $($res.Err.Count) (preskaču se)" })$(if ($res.Header) { ' · prvi red je zaglavlje' })."
    if ($res.Items.Count -gt 0) {
        $ps = @($res.Items | ForEach-Object { $_.Popust } | Sort-Object -Unique)
        $txt += "  Popust: $((@($ps | Select-Object -First 6) | ForEach-Object { '{0:0.##}%' -f $_ }) -join ', ')$(if ($ps.Count -gt 6) { '...' })" +
                "  ·  period: $(@($res.Items | ForEach-Object { $_.Od } | Sort-Object)[0].ToString('dd.MM.yyyy')) - $(@($res.Items | ForEach-Object { $_.Do } | Sort-Object)[-1].ToString('dd.MM.yyyy'))"
    }
    if ($res.ExtraCols) { $txt += '  ·  Kolone iza D se ne čitaju (npr. Cijena 3) - upisuju se samo popust i period.' }
    Set-Msg $a.AkParse $txt $(if ($res.Items.Count -eq 0) { 'err' } elseif ($res.Err.Count) { 'warn' } else { 'ok' }) -NoToast
    $a.AkErrors.Text = ($res.Err -join "`r`n")
    $a.AkErrors.Visibility = $(if ($res.Err.Count) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
    if ($res.Items.Count -gt 0 -and (Get-AkcWh).Count -gt 0) { Update-AkcPreview }
    elseif ($res.Items.Count -gt 0) { Set-Msg $a.AkMsg 'Izaberi objekte na koje se akcija primjenjuje, pa Pregled izmjena.' 'muted' }
}
function Get-AkcParams {
    $a = $state.AkcDlg
    return @{ '@x' = @{ Type = [System.Data.SqlDbType]::Xml; Value = (ConvertTo-CerXml $a.Items @('Ident', 'Popust', 'Od', 'Do')) }; '@wh' = (New-OXmlParam (Get-AkcWh)) }
}
function Update-AkcPreview {
    $a = $state.AkcDlg
    if ($null -eq $a.Items -or $a.Items.Count -eq 0) { Set-Msg $a.AkMsg 'Prvo izaberi Excel fajl sa ispravnim redovima.' 'err'; return }
    if ((Get-AkcWh).Count -eq 0) { Set-Msg $a.AkMsg 'Izaberi bar jedan objekat.' 'err'; return }
    Set-Busy $a.Win $true
    try {
        Invoke-OSql $a.Conn $sqlOpPriceImpPrev (Get-AkcParams) 'table' 300
        $dt = $state.ORes.Tables[0]
        $a.Prev = $dt; $a.AkGrid.ItemsSource = $dt.DefaultView
        $cnt = @{}; foreach ($r in $dt.Rows) { $s = [string]$r['Stanje']; $cnt[$s] = 1 + [int]$cnt[$s] }
        $chg = [int]$cnt['izmjena']; $same = [int]$cnt['bez promjene']
        $recalc = ($a.AkRecalc.IsChecked -eq $true)
        $a.Changes = $(if ($recalc) { $chg + $same } else { $chg })
        Set-Msg $a.AkSum ("Izmjena: $chg    ·    bez promjene: $same$(if ($recalc -and $same) { ' (preračunava im se cijena sa popustom)' })" +
                          $(if ($cnt['nema cijene u objektu']) { "    ·    nema cijene u objektu: $($cnt['nema cijene u objektu'])" }) +
                          $(if ($cnt['nepoznat ident']) { "    ·    nepoznat ident: $($cnt['nepoznat ident'])" })) $(if ($a.Changes -gt 0) { 'text' } else { 'muted' })
        $a.AkApply.IsEnabled = ($a.Changes -gt 0)
        Set-Msg $a.AkMsg $(if ($a.Changes -gt 0) { "Provjeri izmjene, pa Upiši u Pantheon ($(Get-OWhere $a.Conn)). Cijena 3 se ne mijenja." } else { 'Nema ništa za upis.' }) 'muted'
    }
    catch { Set-Msg $a.AkMsg ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $a.Win $false }
}
function Invoke-AkcApply {
    $a = $state.AkcDlg
    if ($null -eq $a.Prev -or $a.Changes -le 0) { return }
    $recalc = ($a.AkRecalc.IsChecked -eq $true)
    $wh = Get-AkcWh
    $lines = @($a.Prev.Rows | Where-Object { [string]$_['Stanje'] -eq 'izmjena' } | ForEach-Object {
        "{0}  {1}:  {2:0.##}% -> {3:0.##}%   {4} - {5}" -f ([string]$_['Ident']).Trim(), $_['Objekat'], $(if ($_['PopustStaro'] -is [DBNull]) { 0 } else { $_['PopustStaro'] }), $_['PopustNovo'],
            ([datetime]$_['OdNovo']).ToString('dd.MM.yyyy'), ([datetime]$_['DoNovo']).ToString('dd.MM.yyyy') })
    $msg = "Upisati akcije u $($a.Changes) cijena $(Get-OWhere $a.Conn)?`r`n`r`nObjekti: $($wh -join ', ')`r`nFajl: $([IO.Path]::GetFileName($a.File))" +
           $(if ($recalc) { "`r`nPreračunavaju se i cijene sa popustom." } else { '' }) + "`r`n`r`n" + (Format-OList $lines) +
           "`r`n`r`nMijenja se samo kolona Akcijski popust (Cijena 3 i ostale cijene ne). Uvoz se upisuje kao dokument Cer IT-a i može se vratiti."
    if (-not (Show-Confirm $a.Win 'Uvoz akcija' $msg 'Upiši u Pantheon' $true)) { return }
    $prm = Get-AkcParams
    $prm['@preracun'] = [int]$(if ($recalc) { 1 } else { 0 })
    $prm['@login'] = (New-OVarchar (([string]$LoginUser) -replace '^.*\\', '') 128)
    $prm['@korisnik'] = (New-CerNText $WinUser 128)
    $prm['@opis'] = (New-CerNText (Get-CerCut ([IO.Path]::GetFileName($a.File)) 500) 500)
    Set-Busy $a.Win $true
    try {
        Invoke-OSql $a.Conn $sqlOpPriceImpApply $prm 'table' 600
        $s = $state.ORes.Tables[0].Rows[0]; $old = $state.ORes.Tables[1]
        $n = [int]$s['Upisano']; $docId = $s['DokumentId']
        $logErr = $(if ($s['GreskaDnevnika'] -is [DBNull]) { '' } else { [string]$s['GreskaDnevnika'] })
        $c3 = [int]$s['Cijena3Vraceno']; $c3o = [int]$s['Cijena3Ostalo']
        $file = ''
        if ($docId -is [DBNull] -and $old.Rows.Count -gt 0) { $file = Save-AkcBackup $a $old $wh }      # dokument nije upisan: prethodne vrijednosti lokalno
        Write-AuditLog ("OPER    [$($a.Conn.Server) / $($a.Conn.Database)]  Akcije: uvoz '$([IO.Path]::GetFileName($a.File))' -> $n cijena, objekti: $($wh -join ', ')" +
                        $(if ($recalc) { ', preracun cijena sa popustom' } else { '' }) +
                        $(if ($docId -isnot [DBNull]) { "; dokument CI-$docId" } else { "; dokument NIJE upisan ($logErr), rezervna kopija: $file" }) +
                        $(if ($c3) { "; Cijena 3 vracena na $c3" } else { '' }))
        $txt = "Akcije upisane: $n cijena ($($wh -join ', '))$(if ($docId -isnot [DBNull]) { " · dokument CI-$docId (može se vratiti)" })."
        if ($logErr) { $txt += "  PAŽNJA: dokument nije upisan ($logErr); prethodne vrijednosti: $file" }
        if ($c3) { $txt += "  Cijena 3 je kod $c3 cijena promijenjena sa strane (triger?) i odmah vraćena$(if ($c3o) { "; kod $c3o je i dalje drugačija - provjeri u Pantheonu" })." }
        $a.Applied = $true; $a.Ok = (-not $logErr -and -not $c3o); $a.Result = $txt
        $a.Win.Close()
    }
    catch {
        Write-AuditLog "OPER    [$($a.Conn.Server) / $($a.Conn.Database)]  Akcije: uvoz '$([IO.Path]::GetFileName($a.File))' NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $a.AkMsg ('Greška, ništa nije upisano: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $a.Win $false }
}
# Rezervna kopija na ovom racunaru - samo kad dokument Cer IT-a ne moze da se upise (vraceno iz UPDATE ... OUTPUT deleted)
function Save-AkcBackup($a, $old, $wh) {
    if (-not (Test-Path -LiteralPath $PrcBackupDir)) { [void](New-Item -ItemType Directory -Path $PrcBackupDir -Force) }
    $iso = { param($v) if ($v -is [DBNull] -or $null -eq $v) { $null } else { ([datetime]$v).ToString('yyyy-MM-ddTHH:mm:ss') } }
    $num = { param($v) if ($v -is [DBNull] -or $null -eq $v) { $null } else { [string]$v } }
    $rows = @(foreach ($r in $old.Rows) {
        [ordered]@{ Ident = ([string]$r['Ident']).Trim(); Objekat = [string]$r['Objekat']; Popust = (& $num $r['Popust']); Od = (& $iso $r['Od']); Do = (& $iso $r['Do'])
                    Cijena = (& $num $r['Cijena']); CijenaRT = (& $num $r['CijenaRT']) } })
    $doc = [ordered]@{ Tip = 'CerIT.akcije'; Vrijeme = (Get-Date).ToString('yyyy-MM-ddTHH:mm:ss'); Server = $a.Conn.Server; Baza = $a.Conn.Database
                       Fajl = $a.File; Objekti = @($wh); Korisnik = [string]$WinUser; Redovi = $rows }
    $path = Join-Path $PrcBackupDir ("Akcije_{0:yyyyMMdd_HHmmss}.json" -f (Get-Date))
    [IO.File]::WriteAllText($path, (ConvertTo-Json -InputObject $doc -Depth 5), (New-Object System.Text.UTF8Encoding($false)))
    return $path
}
# Vrati zadnji uvoz: zadnji nevraceni dokument Cer IT-a vrste Uvoz (za ovu bazu); ako ga nema - stara rezervna kopija
# sa ovog racunara (uvozi iz Cer IT 3.22 - 3.24). Kopija poslije vracanja dobija nastavak .vraceno
function Invoke-AkcRestore {
    $a = $state.AkcDlg
    try {
        Invoke-OSql $a.Conn "SET NOCOUNT ON; IF OBJECT_ID('dbo._CerIT_Akcije', 'U') IS NOT NULL SELECT MAX(anId) FROM dbo._CerIT_Akcije WHERE acVrsta = N'Uvoz' AND adVraceno IS NULL;" @{} 'scalar' 30
        $lastId = $state.ORes
    } catch { Set-Msg $a.AkMsg ('Greška: ' + $_.Exception.Message) 'err'; return }
    if ($null -ne $lastId -and $lastId -isnot [DBNull]) {
        if (Invoke-AkcRevert ([int]$lastId) $a.Win $a.AkMsg $a.Conn) { $a.Applied = $true; $a.Ok = $true; $a.Result = $a.AkMsg.Text; $a.Win.Close() }
        return
    }
    $files = @(Get-ChildItem -LiteralPath $PrcBackupDir -Filter 'Akcije_*.json' -File -ErrorAction SilentlyContinue | Where-Object { $_.Name -notlike '*.vraceno.json' } | Sort-Object Name -Descending)
    $pick = $null; $doc = $null
    foreach ($f in $files) {
        try { $d = [IO.File]::ReadAllText($f.FullName, [Text.Encoding]::UTF8) | ConvertFrom-Json } catch { continue }
        if ([string]$d.Server -eq $a.Conn.Server -and [string]$d.Baza -eq $a.Conn.Database) { $pick = $f; $doc = $d; break }
    }
    if ($null -eq $pick) { Set-Msg $a.AkMsg "Nema uvoza za vraćanje u bazi '$($a.Conn.Database)' (ni dokumenta Cer IT-a vrste Uvoz, ni stare rezervne kopije)." 'err'; return }
    $rows = @($doc.Redovi)
    $when = ([datetime]::ParseExact([string]$doc.Vrijeme, 'yyyy-MM-ddTHH:mm:ss', [Globalization.CultureInfo]::InvariantCulture)).ToString('dd.MM.yyyy HH:mm')
    $msg = "Vratiti $($rows.Count) cijena na stanje prije uvoza od $when (stara rezervna kopija sa ovog računara)?`r`n`r`nFajl uvoza: $([IO.Path]::GetFileName([string]$doc.Fajl))`r`nObjekti: $(@($doc.Objekti) -join ', ')`r`n" +
           "Vraćaju se popust, period i cijene sa popustom; Cijena 3 se ne mijenja.`r`n`r`nPAŽNJA: ako su te cijene u međuvremenu mijenjane (u Pantheonu ili novim uvozom), i te izmjene se prepisuju."
    if (-not (Show-Confirm $a.Win 'Vrati zadnji uvoz akcija' $msg 'Vrati' $true)) { return }
    $items = @($rows | ForEach-Object { [ordered]@{ Ident = $_.Ident; Objekat = $_.Objekat; Popust = $_.Popust; Od = $_.Od; Do = $_.Do; Cijena = $_.Cijena; CijenaRT = $_.CijenaRT } })
    Set-Busy $a.Win $true
    try {
        Invoke-OSql $a.Conn $sqlOpPriceRestore @{ '@x' = @{ Type = [System.Data.SqlDbType]::Xml; Value = (ConvertTo-CerXml $items @('Ident', 'Objekat', 'Popust', 'Od', 'Do', 'Cijena', 'CijenaRT')) }
                                                   '@login' = (New-OVarchar (([string]$LoginUser) -replace '^.*\\', '') 128) } 'scalar' 600
        $n = [int]$state.ORes
        try { Move-Item -LiteralPath $pick.FullName -Destination ($pick.FullName -replace '\.json$', '.vraceno.json') -Force } catch { }
        Write-AuditLog "OPER    [$($a.Conn.Server) / $($a.Conn.Database)]  Akcije: vracen uvoz od $when ($n cijena) iz $($pick.Name)"
        $a.Applied = $true; $a.Ok = $true
        $a.Result = "Vraćen uvoz akcija od $when`: $n cijena."
        $a.Win.Close()
    }
    catch { Set-Msg $a.AkMsg ('Greška, ništa nije vraćeno: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $a.Win $false }
}
$oWin.FindName('BtnImpOC').Add_Click({ Show-AkcImport })
$oWin.FindName('BtnTplOC').Add_Click({ Save-AkcTemplate $oWin $ocStatus })

# ---------- pocetno stanje ----------
Update-AkcItemsHeader
Clear-AkcFilters
if ([string]$state.IniSaved['Operacije/AkcijePrikaz'] -eq 'Cijene') { $akRbPrices.IsChecked = $true } else { Set-AkcView 'D' -NoSave }
