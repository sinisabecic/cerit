
# =====================================================================
#  MODUL "OPERACIJE"  (zamjena za svakodnevne SQL upite: Webshop, Artikli, Racuni, Narudzbe)
# =====================================================================
# Jedan prozor sa bocnim menijem. Svaka stavka menija je jedna operacija; novi upiti se dodaju kao nova stavka.
# Sve izmjene: samo oznaceni redovi, uz potvrdu (spisak starih -> novih vrijednosti), jednom naredbom po izmjeni
# (bez eksplicitne transakcije), sa zapisom u audit log (oznaka OPER).
$opXaml = Get-CerText 'xaml\op.xaml'

# ---------- Prozor za izbor (kupac, nosilac troska) ----------
$pickerXaml = Get-CerText 'xaml\picker.xaml'

$oWin = New-WpfWindow $opXaml
Add-Chrome $oWin

$oLogo       = $oWin.FindName('LogoO')
$oSubTitle   = $oWin.FindName('SubTitleO')
$oBtnTheme   = $oWin.FindName('BtnThemeO')
$oServer     = $oWin.FindName('TxtServerO')
$oDb         = $oWin.FindName('TxtDbO')
$oBtnExport  = $oWin.FindName('BtnExportO')
$oNav        = $oWin.FindName('NavO')
$oPages      = @($oWin.FindName('PageA'), $oWin.FindName('PageP'), $oWin.FindName('PageD'), $oWin.FindName('PageO'), $oWin.FindName('PageR'), $oWin.FindName('PageC'), $oWin.FindName('PageL'))
$OPageKeys   = @('A', 'P', 'D', 'O', 'R', 'C', 'L')    # redoslijed u meniju: Artikli, Slike, Dokumenti, Narudzbenice, Izvjestaji, Cijene i akcije, Logovi (3.55.0)
# 3.34.4: stavka Webshop (ID-evi) je uklonjena iz menija; stranica PageW ostaje u XAML-u skrivena (kod za nju se ne poziva)
function Get-OPageKey { if ($oNav.SelectedIndex -ge 0 -and $oNav.SelectedIndex -lt $OPageKeys.Count) { return $OPageKeys[$oNav.SelectedIndex] }; return '' }
# Webshop
$owIds    = $oWin.FindName('TxtIdsW');   $owIdsInfo = $oWin.FindName('IdsInfoW')
$owBtnLoad = $oWin.FindName('BtnLoadW'); $owBtnClear = $oWin.FindName('BtnClearW')
$owGrid   = $oWin.FindName('GridW');     $owCount = $oWin.FindName('CountW');  $owMiss = $oWin.FindName('MissW')
$owBtnOn  = $oWin.FindName('BtnOnW');    $owBtnOff = $oWin.FindName('BtnOffW'); $owStatus = $oWin.FindName('StatusOW')
# Artikli
$oaSearch = $oWin.FindName('TxtSearchOA'); $oaClass = $oWin.FindName('TxtClassOA'); $oaProd = $oWin.FindName('TxtProdOA')
$oaCmbWeb = $oWin.FindName('CmbWebOA');    $oaCmbStock = $oWin.FindName('CmbStockOA'); $oaCmbAct = $oWin.FindName('CmbActOA'); $oaCmbLock = $oWin.FindName('CmbLockOA')
$oaBrand  = $oWin.FindName('TxtBrandOA')
$oaBtnCols = $oWin.FindName('BtnColsOA'); $oaPopCols = $oWin.FindName('PopColsOA'); $oaColsList = $oWin.FindName('ColsListOA')
$oaColsBase = $oWin.FindName('ColsBaseOA'); $oaColsAll = $oWin.FindName('ColsAllOA')
$oaIds    = $oWin.FindName('TxtIdsOA');    $oaBtnFind = $oWin.FindName('BtnFindOA'); $oaBtnClear = $oWin.FindName('BtnClearOA')
$oaGrid   = $oWin.FindName('GridOA');      $oaCount = $oWin.FindName('CountOA')
$oaCmbOp  = $oWin.FindName('CmbOpOA');     $oaCmbVal = $oWin.FindName('CmbValOA'); $oaTxtVal = $oWin.FindName('TxtValOA')
$oaBtnApply = $oWin.FindName('BtnApplyOA'); $oaStatus = $oWin.FindName('StatusOA')
# Racuni
$odFrom   = $oWin.FindName('TxtFromOD');   $odTo = $oWin.FindName('TxtToOD');       $odCmbGroup = $oWin.FindName('CmbGroupOD')
$odBuyer  = $oWin.FindName('TxtBuyerOD'); $odIssuer = $oWin.FindName('TxtIssuerOD')
$odCmbPeriod = $oWin.FindName('CmbPeriodOD'); $odPeriodInfo = $oWin.FindName('PeriodInfoOD'); $odPnlFrom = $oWin.FindName('PnlFromOD'); $odPnlTo = $oWin.FindName('PnlToOD')
$odCmbTip = $oWin.FindName('CmbTipOD'); $odClerk = $oWin.FindName('TxtClerkOD')
$odTglTypes = $oWin.FindName('TglTypesOD'); $odTypesText = $oWin.FindName('TypesTextOD'); $odPopTypes = $oWin.FindName('PopTypesOD')
$odTypesSearch = $oWin.FindName('TypesSearchOD'); $odTypesList = $oWin.FindName('TypesListOD'); $odTypesInfo = $oWin.FindName('TypesInfoOD')
$odTypesAll = $oWin.FindName('TypesAllOD'); $odTypesNone = $oWin.FindName('TypesNoneOD')
$odKeys   = $oWin.FindName('TxtKeysOD');   $odCd = $oWin.FindName('TxtCdOD');       $odChkNoCd = $oWin.FindName('ChkNoCdOD')
$odIdents = $oWin.FindName('TxtIdentsOD')
$odBtnFind = $oWin.FindName('BtnFindOD');  $odBtnClear = $oWin.FindName('BtnClearOD')
$odGrid   = $oWin.FindName('GridOD')
$odCount  = $oWin.FindName('CountOD');     $odStatus = $oWin.FindName('StatusOD')
$odNewCd  = $oWin.FindName('TxtNewCdOD');  $odBtnPickCd = $oWin.FindName('BtnPickCdOD'); $odChkOnlyEmpty = $oWin.FindName('ChkOnlyEmptyOD')
$odBtnSetCd = $oWin.FindName('BtnSetCdOD')
$odNewBuyer = $oWin.FindName('TxtNewBuyerOD'); $odBtnPickBuyer = $oWin.FindName('BtnPickBuyerOD'); $odBtnSetBuyer = $oWin.FindName('BtnSetBuyerOD')
# Narudzbe
$ooFrom   = $oWin.FindName('TxtFromOO');   $ooTo = $oWin.FindName('TxtToOO');       $ooTypes = $oWin.FindName('TxtTypesOO')
$ooBuyer  = $oWin.FindName('TxtBuyerOO');  $ooWh = $oWin.FindName('TxtWhOO')
$ooKeys   = $oWin.FindName('TxtKeysOO');   $ooBtnFind = $oWin.FindName('BtnFindOO'); $ooBtnClear = $oWin.FindName('BtnClearOO')
$ooIdents = $oWin.FindName('TxtIdentsOO')                                     # 3.56.0: identi artikala
$ooCmbPeriod = $oWin.FindName('CmbPeriodOO'); $ooPeriodInfo = $oWin.FindName('PeriodInfoOO'); $ooPnlPeriod = $oWin.FindName('PnlPeriodOO')
$ooPnlFrom = $oWin.FindName('PnlFromOO'); $ooPnlTo = $oWin.FindName('PnlToOO')
$ooGrid   = $oWin.FindName('GridOO')
$ooCount  = $oWin.FindName('CountOO');     $ooStatus = $oWin.FindName('StatusOO')
$ooNewBuyer = $oWin.FindName('TxtNewBuyerOO'); $ooBtnPickBuyer = $oWin.FindName('BtnPickBuyerOO')
$ooChkCons  = $oWin.FindName('ChkConsOO');     $ooBtnSetBuyer = $oWin.FindName('BtnSetBuyerOO')

# znak Cer IT je vektorski (stil BrandLogo)
$oSubTitle.Text = "Nalog: $LoginUser (Windows, netonly)    |    Licenca: $RoleName"
$oServer.Text = $cfg.Server
$oDb.Text     = $cfg.Database
foreach ($it in @('Svi', 'Da', 'Ne'))                         { [void]$oaCmbWeb.Items.Add($it) }
foreach ($it in @('Sve', 'Ima zalihe', 'Bez zalihe'))         { [void]$oaCmbStock.Items.Add($it) }
foreach ($it in @('Svi', 'Aktivni', 'Neaktivni'))             { [void]$oaCmbAct.Items.Add($it) }
foreach ($it in @('Sve', 'Zaključane', 'Otključane', 'Ograničen rabat')) { [void]$oaCmbLock.Items.Add($it) }
foreach ($it in @('Sve vrste', 'Veleprodaja', 'Maloprodaja')) { [void]$odCmbGroup.Items.Add($it) }
foreach ($it in @('Svi tipovi', 'Nivelacija', 'Popis', 'Prenos')) { [void]$odCmbTip.Items.Add($it) }
$odCmbTip.SelectedIndex = 0
$odCmbTip.ToolTip = "Tip po nazivu vrste dokumenta:`nPrenos = naziv sadrži 'Prenos'`nNivelacija = promjena cijene / nivelacija`nPopis = inventura / popis"
$odClerk.ToolTip = 'Odgovorna osoba na dokumentu: korisničko ime ili ime i prezime (sadrži; kvačice i velika slova nisu bitni).'
$odCmbPeriod.ToolTip = 'Period po datumu dokumenta. Opciono = upiši datum od i do. Bilo kad = svi datumi (uz brojeve dokumenata, ident, kupca, objekat, odgovornog ili nosioca troška). Kad se upišu brojevi dokumenata, period se sam prebaci na Bilo kad, a kad se obrišu - vrati se.'
$oaCmbWeb.SelectedIndex = 0; $oaCmbStock.SelectedIndex = 0; $oaCmbAct.SelectedIndex = 0; $oaCmbLock.SelectedIndex = 0; $odCmbGroup.SelectedIndex = 0
$oBtnExport.ToolTip = "Izvoz glavne tabele sa otvorene stavke menija u Excel (.xlsx), kako je prikazana.`nCtrl+E"
foreach ($tb in @($odFrom, $odTo, $ooFrom, $ooTo)) { $tb.ToolTip = 'Datum, npr. 17.11.2026 (prazno = bez ograničenja). Ikona desno otvara kalendar.' }
$odCmbGroup.ToolTip = "Grupa određuje koje vrste se nude u listi Vrste dokumenta.`nVeleprodaja i maloprodaja su vrste iz upita READ - Neuneseni nosioci troska; Sve vrste = sve iz šifarnika vrsta."
$odTypesSearch.ToolTip = 'Traži po šifri ili nazivu vrste (npr. 31A1, BUDVA, oštećene; % = bilo šta, npr. 31%).'
$odCd.ToolTip = 'Šifra nosioca troška na bar jednoj stavci dokumenta (sadrži).'
$odIdents.ToolTip = ("Dokumenti na kojima je bar jedan od ovih artikala (šifra artikla).`n" +
                     "Jedan ident po redu, ili odvojeni zarezom / tačka-zarezom (razmak je dio identa, npr. USLUGA 8).`n" +
                     "Bez % = tačan ident; sa % = obrazac (npr. 6008%). Važe i ostali filteri (datum, vrste...).")
$ooIdents.ToolTip = ("Narudžbenice na kojima je bar jedan od ovih artikala (šifra artikla).`n" +
                     "Jedan ident po redu, ili odvojeni zarezom / tačka-zarezom. Bez % = tačan ident; sa % = obrazac (npr. 6008%).`n" +
                     "Važe i ostali filteri (period, vrste, kupac, skladište); uz Bilo kad - narudžbenice iz svih godina.")
$ooCmbPeriod.ToolTip = 'Period po datumu narudžbenice. Opciono = upiši datum od i do. Bilo kad = svi datumi (uz ident, kupca, skladište, vrste ili brojeve narudžbenica).'

# Izmjene na stranici Artikli: kolona u tHE_SetItem i ponudjene vrijednosti
$ArtOps = @(
    @{ Name = 'Webshop';          Col = 'acWebShopItem'; Type = 'char';    Vals = @(@{ T = 'Da (T)'; V = 'T' }, @{ T = 'Ne (F)'; V = 'F' }) },
    @{ Name = 'Aktivan';          Col = 'acActive';      Type = 'char';    Vals = @(@{ T = 'Da (T)'; V = 'T' }, @{ T = 'Ne (F)'; V = 'F' }) },
    @{ Name = 'Prikaži u Ateni';  Col = 'acShowAtena';   Type = 'char';    Vals = @(@{ T = 'Da (T)'; V = 'T' }, @{ T = 'Ne (F)'; V = 'F' }) },
    @{ Name = 'Cijena';           Col = 'anMaxRebate';   Type = 'decimal'; Vals = @(@{ T = 'Otključana (-1)'; V = -1 }, @{ T = 'Zaključana (0)'; V = 0 }) },
    @{ Name = 'Klasifikacija';    Col = 'acClassif';     Type = 'text';    Vals = @() },
    @{ Name = 'Outlet (atribut)'; Col = 'Outlet';        Type = 'outlet';  Vals = @(@{ T = 'DA'; V = 'DA' }, @{ T = 'Ukloni (prazno)'; V = '' }) },
    # 3.62.0: atribut Akcija - samo dvije vrijednosti (DA / NE); artiklima bez atributa se dodaje
    @{ Name = 'Akcija (atribut)'; Col = 'Akcija';        Type = 'outlet';  Vals = @(@{ T = 'DA'; V = 'DA' }, @{ T = 'NE'; V = 'NE' }) },
    @{ Name = 'Brend (atribut)';  Col = 'Brend';         Type = 'brand';   Vals = @() },
    # 3.49.0: padajuci meni sa pretragom (lista iz baze, moze i nova vrijednost); Proizvodjac = polje po zelji SA
    @{ Name = 'Proizvođač';       Col = 'acFieldSA';     Type = 'list';    List = 'proizv'; Max = 255; Vals = @() },
    @{ Name = 'Primarni dobavljač'; Col = 'acSupplier';  Type = 'list';    List = 'dob';    Max = 30;  Vals = @() }
)
foreach ($op in $ArtOps) { [void]$oaCmbOp.Items.Add($op.Name) }
# 3.65.0: izmjene = $ArtOps + svi atributi artikala iz baze (Update-OArtAttrOps, poslije pretrage / otvaranja menija); stavka po indeksu: Get-OArtOp
$state.OAOps = New-Object System.Collections.ArrayList
foreach ($op in $ArtOps) { [void]$state.OAOps.Add($op) }
$state.OAOpsKey = ''
