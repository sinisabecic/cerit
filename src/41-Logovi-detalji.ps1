# =====================================================================
#  OPERACIJE - LOGOVI: DETALJI RADNJE (3.55.0)
# =====================================================================
# Dvoklik na red u Logovima: ko je, kada i sa kog racunara sta uradio; sta je tacno promijenjeno (staro -> novo) i istorija
# istog zapisa (dokument, subjekat, kontakt / korisnik, blagajna; artikal: kreiranje, zadnja izmjena i cijene po objektima).
# Staro / novo: red istorije (_Undo) cuva vrijednosti PRIJE izmjene; stanje POSLIJE je sljedeci red istorije istog zapisa
# ili trenutni zapis u tabeli. Izmjene van Pantheona (Cer IT, SQL) nemaju red istorije - vidi se samo ko / kada (zadnja izmjena).
# Lozinke, PIN-ovi, slike i potpisi se ne citaju (Get-OLogColList).
$logDetailXaml = Get-CerText 'xaml\logDetail.xaml'
$state.OLogDlg = $null

$OLogSecret = @('acPassword', 'acPINLoginData', 'acPIN', 'acPhoto', 'acSignature', 'acRFID', 'acCerPub', 'acCerTime', 'acBakPassword', 'acCryptPass', 'acPasswordSalt', 'acPasswordKey')
$OLogBinTypes = @('varbinary', 'binary', 'image', 'timestamp', 'rowversion', 'xml', 'sql_variant', 'geography', 'geometry', 'hierarchyid')
$OLogUserCols = @('anClerk', 'anNoteClerk', 'anSigner1', 'anSigner2', 'anSigner3', 'anUserIns', 'anUserChg', 'anUserId', 'anUserID', '_dl_UserCh')
# polja koja Pantheon sam preracunava / interni brojevi (prikaz samo uz "i tehnicka polja")
$OLogTechRe = '^(adTimeChg|anUserChg|adTimeIns|anUserIns|anQId|anMoveQId|anOrderQId|acKeyView|_dl_.*|anPV.*|anStock.*|anSequence|anRound.*|anUMDecPlaces|anQtyTemp|anQtyConverted|anTurnoverQty|anSeqWhNo.*|adDateTimePrint|anCounter|anNo)$'
# nazivi polja Pantheona (dokument, stavka, subjekat, kontakt, prava, blagajna)
$OLogLabels = @{
    acKey = 'Ključ dokumenta'; acDocType = 'Vrsta dokumenta'; adDate = 'Datum'; acReceiver = 'Primalac (kupac)'; acIssuer = 'Izdavalac'; acReceiverStock = 'Primalac - skladište'
    acIssuerStock = 'Izdavalac - skladište'; acPrsn3 = 'Treće lice'; acContactPrsn = 'Kontakt osoba'; acContactPrsn3 = 'Kontakt trećeg lica'; acDoc1 = 'Veza 1'; adDateDoc1 = 'Datum veze 1'
    acDoc2 = 'Veza 2'; adDateDoc2 = 'Datum veze 2'; acStatement = 'Izjava na ispisu'; acWayOfSale = 'Način prodaje'; acPriceRate = 'Cjenovni razred'; acPayMethod = 'Način plaćanja'
    acDelivery = 'Način isporuke'; adDateInv = 'Datum fakture'; anDaysForPayment = 'Dana za plaćanje'; adDateDue = 'Datum dospijeća'; anValue = 'Vrijednost'; anVAT = 'PDV'
    anDiscount = 'Popust'; anForPay = 'Za plaćanje'; anClerk = 'Referent'; acCurrency = 'Valuta'; anCurrValue = 'Vrijednost u valuti'; acRefNo1 = 'Poziv na broj 1'; acRefNo2 = 'Poziv na broj 2'
    acRefNo3 = 'Poziv na broj 3'; acRefNo4 = 'Poziv na broj 4'; acDept = 'Odjeljenje'; anRebate = 'Rabat'; acPosted = 'Proknjižen'; adDateVAT = 'Datum PDV-a'; acNote = 'Napomena'
    acNote2 = 'Napomena 2'; acNote3 = 'Napomena 3'; acInternalNote = 'Interna napomena'; acDeptOut = 'Odjeljenje (izlaz)'; acCostDrvOut = 'Nosilac troška (izlaz)'; acCostDrv = 'Nosilac troška'
    acVerifyStatus = 'Status provjere'; acVerifiedPrices = 'Provjerene cijene'; acFiskPrintNo = 'Fiskalni broj'; acFiscStatus = 'Status fiskalizacije'; adTimeFiscal = 'Vrijeme fiskalizacije'
    acTransporter = 'Prevoznik'; acVehicleRegistrationNumber = 'Registracija vozila'; acAddress = 'Adresa'; acPost = 'Pošta'; acContractNo = 'Broj ugovora'; acParity = 'Paritet'
    acISOCountry = 'Država'; anFXRate = 'Kurs'; anSigner1 = 'Potpisnik 1'; anSigner2 = 'Potpisnik 2'; anSigner3 = 'Potpisnik 3'; adSigned1 = 'Potpisano 1'; adSigned2 = 'Potpisano 2'
    adSigned3 = 'Potpisano 3'; anNoteClerk = 'Napomenu upisao'; acLoyaltyCard = 'Kartica lojalnosti'; anTransport = 'Prevoz'; anDuty = 'Carina'; anDirectCost = 'Zavisni troškovi'
    acStornoType = 'Vrsta storna'; acRetailSale = 'Maloprodaja'; anPaid2 = 'Plaćeno'; anVATBase = 'Osnovica PDV'
    acIdent = 'Ident'; acName = 'Naziv'; anQty = 'Količina'; acUM = 'JM'; anPrice = 'Cijena'; anRebate1 = 'Rabat 1 %'; anRebate2 = 'Rabat 2 %'; anRebate3 = 'Rabat 3 %'
    acVATCode = 'Šifra PDV'; anStockPrice = 'Nabavna cijena (zalihe)'; anRTPrice = 'MP cijena'; anRTPriceP = 'Marža %'; anSalePrice = 'Prodajna cijena'; anWSPrice = 'VP cijena'
    anWSPriceP = 'VP marža %'; anWSPrice2 = 'VP cijena 2'; anPackQty = 'Količina pakovanja'; anRetailPrice = 'Maloprodajna cijena'; anPriceCurrency = 'Cijena u valuti'
    acLnkKey = 'Vezni dokument'; anLnkNo = 'Vezna stavka'; acPackNum = 'Broj pakovanja'; anExcise = 'Akciza'; acOrigin = 'Porijeklo'; anVATIn = 'Ulazni PDV'; acUM2 = 'JM 2'
    acSubject = 'Šifra subjekta'; acName2 = 'Naziv'; acName3 = 'Naziv 2'; acCountry = 'Država'; acCode = 'Šifra / PIB'; acRegNo = 'Matični broj'; acVATCodePrefix = 'PDV prefiks'
    acPhone = 'Telefon'; acFax = 'Faks'; anLimit = 'Kreditni limit'; acBuyer = 'Kupac'; acSupplier = 'Dobavljač'; acWarehouse = 'Skladište / objekat'; acActive = 'Aktivan'
    acSubjTypeBuyer = 'Tip kupca'; acSubjTypeSupp = 'Tip dobavljača'; anMaxRebate = 'Maks. rabat %'; anMaxDaysPayDelay = 'Maks. kašnjenje plaćanja (dana)'; acBank = 'Banka'
    acSuppPayMet = 'Način plaćanja dobavljaču'; anSuppPayDays = 'Dana za plaćanje dobavljaču'; acPayer = 'Platilac'; acActivityCode = 'Djelatnost'; acHTTPPath = 'Web stranica'
    acSurname = 'Prezime'; acUserId = 'Prijava (korisnik Pantheona)'; acFunction = 'Funkcija'; acMiddle = 'Srednje ime'; acPrefix = 'Prefiks'; anUserGroup = 'Grupa korisnika'
    acLangID = 'Jezik'; acProfile = 'Profil'; acWeb = 'Web pristup'; acTitle = 'Titula'; acContact = 'Kontakt'; acDefLang = 'Jezik'; acWorkerContact = 'Radnik'; adBDay = 'Datum rođenja'
    acPermit = 'Dozvola'; anPermissionSelect = 'Pregled'; anPermissionUpdate = 'Izmjena'; anPermissionDelete = 'Brisanje'; anIsInherited = 'Naslijeđeno od grupe'; anIsAcquired = 'Stečeno'
    anDaysForCha = 'Dana za izmjene'; acChild = 'Funkcija / prava'
    anPaid = 'Plaćeno'; anRefund = 'Vraćeno'; acLocked = 'Zaključan'; acStatus = 'Status'; anAmount = 'Iznos'; acAcct = 'Konto'; acLinkDoc = 'Vezni dokument'; anInstalment = 'Rata'
    anAmountCurr = 'Iznos u valuti'; acIsRefund = 'Povrat'; anDebit = 'Duguje'; anCredit = 'Potražuje'
}
foreach ($x in 'ABCDEFGHIJ'.ToCharArray()) { $OLogLabels['acFieldS' + $x] = "Polje po želji S$x"; $OLogLabels['anFieldN' + $x] = "Brojčano polje N$x" }
foreach ($x in 'ABCD'.ToCharArray()) { $OLogLabels['adFieldD' + $x] = "Datumsko polje D$x" }

# ---------- pomocne ----------
# kolone za citanje: bez lozinki / PIN-ova / slika / binarnih (redom kao u tabeli)
function Get-OLogColList($m, [string]$t, [string]$alias) {
    $x = $m.T[$t]
    if ($null -eq $x -or -not $x.On) { return $null }
    $cols = New-Object System.Collections.ArrayList
    foreach ($c in $x.ColList) {
        if ($OLogSecret -contains $c) { continue }
        if ($OLogBinTypes -contains ([string]$x.Cols[$c]).ToLowerInvariant()) { continue }
        [void]$cols.Add("$alias.[" + $c.Replace(']', ']]') + ']')
    }
    if ($cols.Count -eq 0) { return $null }
    return ($cols -join ', ')
}
function Format-OLogVal($v, [string]$col) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return '' }
    if ($v -is [datetime]) { if ($v.TimeOfDay.Ticks -eq 0) { return $v.ToString('dd.MM.yyyy') }; return $v.ToString('dd.MM.yyyy HH:mm:ss') }
    if ($v -is [bool]) { return $(if ($v) { 'DA' } else { 'NE' }) }
    if ($v -is [double] -or $v -is [decimal] -or $v -is [single]) { return Format-OLogQty $v }
    if ($v -is [int] -or $v -is [long] -or $v -is [int16] -or $v -is [byte]) {
        if ($OLogUserCols -contains $col -and [long]$v -gt 0) { $u = Get-OLogUser ([int]$v); return $u.Name + $(if ($u.Login) { " ($($u.Login))" } else { '' }) }
        return [string]$v
    }
    if ($v -is [byte[]]) { return '(binarno)' }
    return ([string]$v).Trim()
}
function Get-OLogRowSummary($r) {
    $p = New-Object System.Collections.ArrayList
    $cs = $r.Table.Columns
    foreach ($c in @('anNo', 'acIdent', 'acName', 'anQty', 'acUM', 'anPrice', 'anRebate', 'anAmount', 'acPayMethod', 'acFunction', 'acPermit', 'acChild')) {
        if (-not $cs.Contains($c)) { continue }
        $v = Format-OLogVal $r[$c] $c
        if (-not $v) { continue }
        switch ($c) {
            'anNo'    { [void]$p.Add("stavka $v") }
            'acIdent' { [void]$p.Add($v) }
            'acName'  { [void]$p.Add($v) }
            'acUM'    { if ($p.Count -gt 0 -and ([string]$p[$p.Count - 1]).StartsWith('kol. ')) { $p[$p.Count - 1] = [string]$p[$p.Count - 1] + " $v" } }
            default   { $l = $OLogLabels[$c]; [void]$p.Add($(if ($c -eq 'anQty') { "kol. $v" } elseif ($l) { "$($l.ToLowerInvariant()) $v" } else { "$c $v" })) }
        }
    }
    return ($p -join ' · ')
}
# razlike dva stanja istog zapisa -> redovi (Stavka, Polje, Prije, Poslije, Teh)
function Add-OLogDiffRows($before, $after, [string]$lab, $out) {
    foreach ($col in $before.Table.Columns) {
        $n = $col.ColumnName
        if ($n.StartsWith('_dl_') -or -not $after.Table.Columns.Contains($n)) { continue }
        $v1 = Format-OLogVal $before[$n] $n
        $v2 = Format-OLogVal $after[$n] $n
        if ($v1 -ceq $v2) { continue }
        if (@('T', 'F', '') -contains $v1 -and @('T', 'F', '') -contains $v2) {
            $v1 = $(switch ($v1) { 'T' { 'DA' } 'F' { 'NE' } default { '' } }); $v2 = $(switch ($v2) { 'T' { 'DA' } 'F' { 'NE' } default { '' } })
        }
        $lbl = $OLogLabels[$n]
        [void]$out.Add(@{ Stavka = $lab; Polje = $(if ($lbl) { $lbl } else { $n }); Prije = $v1; Poslije = $v2; Teh = ($null -eq $lbl -or $n -match $OLogTechRe); Col = $n })
    }
}
# promjene u prozoru vremena [a, b] korisnika $user: red istorije = stanje PRIJE; stanje POSLIJE = sljedeci red istog zapisa
# (bilo ciji) ili trenutni zapis. $ids = kolone koje odredjuju zapis (prazno = jedan zapis). Vraca broj zapisa sa promjenom.
function Get-OLogChanges($undo, $cur, [string[]]$ids, [datetime]$a, [datetime]$b, [int]$user, [scriptblock]$label, $out) {
    if ($null -eq $undo -or $undo.Rows.Count -eq 0 -or -not $undo.Columns.Contains('_dl_LastCh')) { return 0 }
    $useIds = @($ids | Where-Object { $undo.Columns.Contains($_) })
    $idOf = { param($r) if ($useIds.Count -eq 0) { return '*' }; return (@(foreach ($c in $useIds) { [string]$r[$c] }) -join '|') }
    $grp = @{}; $order = New-Object System.Collections.ArrayList
    foreach ($r in $undo.Rows) {
        if ($r['_dl_LastCh'] -is [System.DBNull]) { continue }
        $k = & $idOf $r
        if (-not $grp.ContainsKey($k)) { $grp[$k] = New-Object System.Collections.ArrayList; [void]$order.Add($k) }
        [void]$grp[$k].Add($r)
    }
    $curBy = @{}
    $curOk = ($null -ne $cur -and $useIds.Count -eq @($ids).Count)
    if ($curOk) { foreach ($c in $useIds) { if (-not $cur.Columns.Contains($c)) { $curOk = $false } } }
    if ($curOk) { foreach ($r in $cur.Rows) { $curBy[(& $idOf $r)] = $r } }
    $n = 0
    foreach ($k in $order) {
        $l = $grp[$k]
        $in = @(foreach ($r in $l) {
            $t = [datetime]$r['_dl_LastCh']
            if ($t -ge $a -and $t -le $b -and ($user -lt 0 -or (Get-OLogInt $r['_dl_UserCh']) -eq $user)) { $r }
        })
        if ($in.Count -eq 0) { continue }
        $n++
        $before = $in[0]; $lastIn = $in[$in.Count - 1]
        $lab = & $label $before
        if ((Get-OLogStr $lastIn['_dl_TypeCh']).ToUpperInvariant() -eq 'D') {
            [void]$out.Add(@{ Stavka = $lab; Polje = '(obrisano)'; Prije = (Get-OLogRowSummary $before); Poslije = ''; Teh = $false; Col = '' })
            continue
        }
        $after = $null
        $idx = $l.IndexOf($lastIn)
        if ($idx -ge 0 -and $idx -lt $l.Count - 1) { $after = $l[$idx + 1] } elseif ($curBy.ContainsKey($k)) { $after = $curBy[$k] }
        if ($null -eq $after) {
            [void]$out.Add(@{ Stavka = $lab; Polje = '(stanje poslije nije sačuvano)'; Prije = (Get-OLogRowSummary $before); Poslije = 'zapis je kasnije obrisan'; Teh = $false; Col = '' })
            continue
        }
        $c0 = $out.Count
        Add-OLogDiffRows $before $after $lab $out
        if ($out.Count -eq $c0) { [void]$out.Add(@{ Stavka = $lab; Polje = '(snimljeno bez promjene vrijednosti)'; Prije = ''; Poslije = ''; Teh = $true; Col = '' }) }
    }
    return $n
}
function Get-OLogItemLabel($r) {
    $cs = $r.Table.Columns
    $no = $(if ($cs.Contains('anNo')) { Format-OLogVal $r['anNo'] 'anNo' } else { '' })
    $id = $(if ($cs.Contains('acIdent')) { Get-OLogStr $r['acIdent'] } else { '' })
    $nm = $(if ($cs.Contains('acName')) { Get-OLogStr $r['acName'] } else { '' })
    return (@(@($(if ($no) { "Stavka $no" } else { 'Stavka' }), $id, $nm) | Where-Object { $_ }) -join ' · ')
}

# ---------- upiti za detalje (prema indeksima kao i pretraga) ----------
function Get-OLogEmptySql { return "SELECT CAST(NULL AS datetime) AS _dl_LastCh WHERE 1 = 0;`r`n" }
function New-OLogDetailSql($m, [string]$kind) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("SET NOCOUNT ON;`r`n")
    $r = @{ Sql = ''; ModeH = ''; ModeI = ''; Ok = $true; Why = '' }
    switch ($kind) {
        'DOC' {
            $mv = Get-OLogTab $m 'tHE_Move'; $cm = Get-OLogColList $m 'tHE_Move' 'm'
            if (-not $cm) { $r.Ok = $false; $r.Why = 'tHE_Move nije dostupna'; return $r }
            $r.ModeH = Get-OLogUndoMode $m 'tHE_Move_UNDO' @('key', 'qid', 'time')
            $r.ModeI = Get-OLogUndoMode $m 'tHE_MoveItem_Undo' @('key', 'move', 'qid', 'time')
            [void]$sb.Append("DECLARE @q int = (SELECT TOP (1) anQId FROM $mv WITH (NOLOCK) WHERE acKey = @key);`r`nIF @q IS NULL SET @q = @qid;`r`n")
            [void]$sb.Append("DECLARE @ins datetime = (SELECT TOP (1) adTimeIns FROM $mv WITH (NOLOCK) WHERE acKey = @key);`r`n")
            [void]$sb.Append("SELECT $cm FROM $mv m WITH (NOLOCK) WHERE m.acKey = @key;`r`n")
            $ch = Get-OLogColList $m 'tHE_Move_UNDO' 'u'; $uh = Get-OLogTab $m 'tHE_Move_UNDO'
            switch ($r.ModeH) {
                'key'  { [void]$sb.Append("SELECT $ch FROM $uh u WITH (NOLOCK) WHERE u.acKey = @key ORDER BY u._dl_LastCh;`r`n") }
                'qid'  { [void]$sb.Append("SELECT $ch FROM $uh u WITH (NOLOCK) WHERE u.anQId = @q ORDER BY u._dl_LastCh;`r`n") }
                'time' { [void]$sb.Append("SELECT $ch FROM $uh u WITH (NOLOCK) WHERE u._dl_LastCh >= @wa AND u._dl_LastCh < @wb AND u.acKey = @key ORDER BY u._dl_LastCh;`r`n") }
                default { [void]$sb.Append((Get-OLogEmptySql)) }
            }
            $ci = Get-OLogColList $m 'tHE_MoveItem' 'i'; $it = Get-OLogTab $m 'tHE_MoveItem'
            $lk = (Get-OLogItemLink $m 'tHE_MoveItem' 'i' 'anMoveQId').Replace('d.anQId', '@q').Replace('d.acKey', '@key')
            if ($ci) { [void]$sb.Append("SELECT $ci FROM $it i WITH (NOLOCK) WHERE $lk ORDER BY i.anNo;`r`n") } else { [void]$sb.Append((Get-OLogEmptySql)) }
            $cu = Get-OLogColList $m 'tHE_MoveItem_Undo' 'u'; $ui = Get-OLogTab $m 'tHE_MoveItem_Undo'
            switch ($r.ModeI) {
                'key'  { [void]$sb.Append("SELECT $cu FROM $ui u WITH (NOLOCK) WHERE u.acKey = @key ORDER BY u._dl_LastCh;`r`n") }
                'move' { [void]$sb.Append("SELECT $cu FROM $ui u WITH (NOLOCK) WHERE u.anMoveQId = @q ORDER BY u._dl_LastCh;`r`n") }
                'qid'  {
                    [void]$sb.Append("CREATE TABLE #q (anQId int NOT NULL PRIMARY KEY);`r`n")
                    if ($ci) { [void]$sb.Append("INSERT INTO #q (anQId) SELECT DISTINCT i.anQId FROM $it i WITH (NOLOCK) WHERE $lk AND i.anQId IS NOT NULL;`r`n") }
                    if (Test-OLogTab $m 'tPA_PrimaryKeyStringIntDeletes' @('acTableName', 'acStringKey1', 'anQId')) {
                        [void]$sb.Append('INSERT INTO #q (anQId) SELECT DISTINCT p.anQId FROM ' + (Get-OLogTab $m 'tPA_PrimaryKeyStringIntDeletes') +
                            " p WITH (NOLOCK) WHERE p.acTableName = 'tHE_MoveItem' AND p.acStringKey1 = @key AND p.anQId IS NOT NULL AND NOT EXISTS (SELECT 1 FROM #q z WHERE z.anQId = p.anQId);`r`n")
                    }
                    [void]$sb.Append("SELECT $cu FROM #q x INNER JOIN $ui u WITH (NOLOCK) ON u.anQId = x.anQId ORDER BY u._dl_LastCh OPTION (LOOP JOIN);`r`n")
                }
                'time' { [void]$sb.Append("SELECT $cu FROM $ui u WITH (NOLOCK) WHERE u._dl_LastCh >= @wa AND u._dl_LastCh < @wb AND u.acKey = @key ORDER BY u._dl_LastCh;`r`n") }
                default { [void]$sb.Append((Get-OLogEmptySql)) }
            }
            if (Test-OLogTab $m 'tPA_ReportLog' @('adTime', 'anUserId', 'acReport', 'acParameters', 'acType', 'acHostName')) {
                $jn = ''; $nm = 'NULL'
                if (Test-OLogTab $m 'tPA_Reports' @('acReport', 'acName')) { $jn = ' LEFT JOIN ' + (Get-OLogTab $m 'tPA_Reports') + ' rp WITH (NOLOCK) ON rp.acReport = r.acReport'; $nm = 'rp.acName' }
                [void]$sb.Append("SELECT TOP (300) r.adTime, r.anUserId, r.acHostName, r.acType, r.acReport, $nm AS acName FROM " + (Get-OLogTab $m 'tPA_ReportLog') + " r WITH (NOLOCK)$jn" +
                    " WHERE r.adTime >= DATEADD(DAY, -1, ISNULL(@ins, @wa)) AND r.adTime < DATEADD(DAY, $OLogRpDays, ISNULL(@ins, @wa)) AND r.acParameters = @key ORDER BY r.adTime DESC;`r`n")
            } else { [void]$sb.Append((Get-OLogEmptySql)) }
            if ((Test-OLogTab $m 'tHE_MoveCash_Undo' @('_dl_LastCh', '_dl_TypeCh', '_dl_UserCh', 'acKey', 'anNo', 'acPayMethod', 'anAmount')) -and (Test-OLogSmall $m 'tHE_MoveCash_Undo')) {
                [void]$sb.Append('SELECT u._dl_LastCh, u._dl_TypeCh, u._dl_UserCh, u.acKey, u.anNo, u.acPayMethod, u.anAmount FROM ' + (Get-OLogTab $m 'tHE_MoveCash_Undo') +
                    " u WITH (NOLOCK) WHERE u.acKey = @key ORDER BY u._dl_LastCh;`r`n")
            } else { [void]$sb.Append((Get-OLogEmptySql)) }
        }
        'CASH' {
            $c1 = Get-OLogColList $m 'tHE_CashReg' 'c'; $c2 = Get-OLogColList $m 'tHE_CashReg_Undo' 'u'; $c3 = Get-OLogColList $m 'tHE_CashRegItem' 'i'; $c4 = Get-OLogColList $m 'tHE_CashRegItem_Undo' 'u'
            [void]$sb.Append($(if ($c1) { "SELECT $c1 FROM " + (Get-OLogTab $m 'tHE_CashReg') + " c WITH (NOLOCK) WHERE c.acKey = @key;`r`n" } else { Get-OLogEmptySql }))
            [void]$sb.Append($(if ($c2) { "SELECT $c2 FROM " + (Get-OLogTab $m 'tHE_CashReg_Undo') + " u WITH (NOLOCK) WHERE u.acKey = @key ORDER BY u._dl_LastCh;`r`n" } else { Get-OLogEmptySql }))
            [void]$sb.Append($(if ($c3) { "SELECT $c3 FROM " + (Get-OLogTab $m 'tHE_CashRegItem') + " i WITH (NOLOCK) WHERE i.acKey = @key ORDER BY i.anNo;`r`n" } else { Get-OLogEmptySql }))
            [void]$sb.Append($(if ($c4) { "SELECT $c4 FROM " + (Get-OLogTab $m 'tHE_CashRegItem_Undo') + " u WITH (NOLOCK) WHERE u.acKey = @key ORDER BY u._dl_LastCh;`r`n" } else { Get-OLogEmptySql }))
        }
        'SUBJ' {
            $c1 = Get-OLogColList $m 'tHE_SetSubj' 's'; $c2 = Get-OLogColList $m 'tHE_SetSubj_Undo' 'u'
            [void]$sb.Append($(if ($c1) { "SELECT $c1 FROM " + (Get-OLogTab $m 'tHE_SetSubj') + " s WITH (NOLOCK) WHERE s.acSubject = @key;`r`n" } else { Get-OLogEmptySql }))
            [void]$sb.Append($(if ($c2) { "SELECT $c2 FROM " + (Get-OLogTab $m 'tHE_SetSubj_Undo') + " u WITH (NOLOCK) WHERE u.acSubject = @key ORDER BY u._dl_LastCh;`r`n" } else { Get-OLogEmptySql }))
        }
        'CONTACT' {
            $c1 = Get-OLogColList $m 'tHE_SetSubjContact' 'c'; $c2 = Get-OLogColList $m 'tHE_SetSubjContact_Undo' 'u'
            [void]$sb.Append($(if ($c1) { "SELECT $c1 FROM " + (Get-OLogTab $m 'tHE_SetSubjContact') + " c WITH (NOLOCK) WHERE c.anUserID = @cilj;`r`n" } else { Get-OLogEmptySql }))
            [void]$sb.Append($(if ($c2) { "SELECT $c2 FROM " + (Get-OLogTab $m 'tHE_SetSubjContact_Undo') + " u WITH (NOLOCK) WHERE u.anUserID = @cilj ORDER BY u._dl_LastCh;`r`n" } else { Get-OLogEmptySql }))
        }
        'AUTHO' {
            $c1 = Get-OLogColList $m 'tPA_UserAutho' 'a'; $c2 = Get-OLogColList $m 'tPA_UserAutho_Undo' 'u'; $ua = Get-OLogTab $m 'tPA_UserAutho_Undo'
            if (-not $c2) { $r.Ok = $false; $r.Why = 'tPA_UserAutho_Undo nije dostupna'; return $r }
            $fs = "SELECT u.acFunction FROM $ua u WITH (NOLOCK) WHERE u.anUserId = @cilj AND u._dl_LastCh >= @wa AND u._dl_LastCh <= @wb"
            [void]$sb.Append($(if ($c1) { "SELECT $c1 FROM " + (Get-OLogTab $m 'tPA_UserAutho') + " a WITH (NOLOCK) WHERE a.anUserId = @cilj AND a.acFunction IN ($fs);`r`n" } else { Get-OLogEmptySql }))
            [void]$sb.Append("SELECT TOP (3000) $c2 FROM $ua u WITH (NOLOCK) WHERE u.anUserId = @cilj AND u._dl_LastCh >= @wa ORDER BY u._dl_LastCh;`r`n")
            if (Test-OLogTab $m 'tPA_SetAuthoFunc' @('acFunction', 'acName')) { [void]$sb.Append('SELECT f.acFunction, f.acName FROM ' + (Get-OLogTab $m 'tPA_SetAuthoFunc') + " f WITH (NOLOCK) WHERE f.acFunction IN ($fs);`r`n") }
            else { [void]$sb.Append("SELECT CAST(NULL AS varchar(50)) AS acFunction, CAST(NULL AS varchar(100)) AS acName WHERE 1 = 0;`r`n") }
        }
        default {
            # DOCTYPE, AUTHOFUNC, GROUPPROF, PARAM: trenutni zapis + istorija od pocetka radnje (stanje poslije = sljedeci red)
            $map = @{ DOCTYPE = @('tPA_SetDocType', 'u.acDocType = @key', 'b.acDocType = @key'); AUTHOFUNC = @('tPA_SetAuthoFunc', 'u.acFunction = @key', 'b.acFunction = @key')
                      GROUPPROF = @('tPA_UserGroupProfile', 'u.anUserGroup = @cilj', 'b.anUserGroup = @cilj') }
            $base = $null; $cu = '1 = 1'; $cb = '1 = 1'
            if ($kind -eq 'PARAM') { $base = $null } elseif ($map.ContainsKey($kind)) { $base = $map[$kind][0]; $cu = $map[$kind][1]; $cb = $map[$kind][2] } else { $r.Ok = $false; $r.Why = $kind; return $r }
            $r.Base = $base
            $r.Undo = $(if ($base) { $base + '_Undo' } else { '' })
            if ($kind -eq 'PARAM') { $r.Undo = '@@PARAM@@' }
            $r.CondU = $cu; $r.CondB = $cb
        }
    }
    $r.Sql = $sb.ToString()
    return $r
}
# opsti detalji (vrsta dokumenta, funkcija, prava grupe, parametri): tabela iz reda pretrage
function New-OLogGenericSql($m, $r, [string]$paramTable) {
    $base = $r.Base; $undo = $r.Undo
    if ($undo -eq '@@PARAM@@') { $base = $paramTable; $undo = $paramTable + '_Undo' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("SET NOCOUNT ON;`r`n")
    $c1 = $(if ($base) { Get-OLogColList $m $base 'b' } else { $null }); $c2 = Get-OLogColList $m $undo 'u'
    [void]$sb.Append($(if ($c1) { "SELECT $c1 FROM " + (Get-OLogTab $m $base) + " b WITH (NOLOCK) WHERE $($r.CondB);`r`n" } else { Get-OLogEmptySql }))
    [void]$sb.Append($(if ($c2) { "SELECT TOP (500) $c2 FROM " + (Get-OLogTab $m $undo) + " u WITH (NOLOCK) WHERE $($r.CondU) AND u._dl_LastCh >= @wa ORDER BY u._dl_LastCh;`r`n" } else { Get-OLogEmptySql }))
    return $sb.ToString()
}
function New-OLogArtSql($m) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("SET NOCOUNT ON;`r`n")
    if (Test-OLogTab $m 'tHE_SetItem' @('acIdent', 'acName', 'adTimeIns', 'anUserIns', 'adTimeChg', 'anUserChg')) {
        [void]$sb.Append('SELECT s.acIdent, s.acName, s.adTimeIns, s.anUserIns, s.adTimeChg, s.anUserChg FROM ' + (Get-OLogTab $m 'tHE_SetItem') + " s WITH (NOLOCK) WHERE s.acIdent = @key;`r`n")
    } else { [void]$sb.Append((Get-OLogEmptySql)) }
    if (Test-OLogTab $m 'tHE_SetItemPriceForWrh' @('acIdent', 'acWarehouse', 'anRTPrice', 'adTimeChg', 'anUserChg', 'adTimeIns')) {
        [void]$sb.Append('SELECT TOP (100) p.acWarehouse, p.anRTPrice, p.adTimeIns, p.adTimeChg, p.anUserChg FROM ' + (Get-OLogTab $m 'tHE_SetItemPriceForWrh') + " p WITH (NOLOCK) WHERE p.acIdent = @key ORDER BY p.adTimeChg DESC;`r`n")
    } else { [void]$sb.Append((Get-OLogEmptySql)) }
    return $sb.ToString()
}
function New-OLogOrderSql($m) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append("SET NOCOUNT ON;`r`n")
    $c1 = Get-OLogColList $m 'tHE_Order' 'o'
    [void]$sb.Append($(if ($c1) { "SELECT $c1 FROM " + (Get-OLogTab $m 'tHE_Order') + " o WITH (NOLOCK) WHERE o.acKey = @key;`r`n" } else { Get-OLogEmptySql }))
    if (Test-OLogTab $m 'tPA_ReportLog' @('adTime', 'anUserId', 'acReport', 'acParameters', 'acType', 'acHostName')) {
        $jn = ''; $nm = 'NULL'
        if (Test-OLogTab $m 'tPA_Reports' @('acReport', 'acName')) { $jn = ' LEFT JOIN ' + (Get-OLogTab $m 'tPA_Reports') + ' rp WITH (NOLOCK) ON rp.acReport = r.acReport'; $nm = 'rp.acName' }
        $ins = $(if ($c1) { 'DECLARE @ins datetime = (SELECT TOP (1) adTimeIns FROM ' + (Get-OLogTab $m 'tHE_Order') + " WITH (NOLOCK) WHERE acKey = @key);`r`n" } else { "DECLARE @ins datetime = NULL;`r`n" })
        [void]$sb.Append($ins)
        [void]$sb.Append("SELECT TOP (300) r.adTime, r.anUserId, r.acHostName, r.acType, r.acReport, $nm AS acName FROM " + (Get-OLogTab $m 'tPA_ReportLog') + " r WITH (NOLOCK)$jn" +
            " WHERE r.adTime >= DATEADD(DAY, -1, ISNULL(@ins, @wa)) AND r.adTime < DATEADD(DAY, $OLogRpDays, ISNULL(@ins, @wa)) AND r.acParameters = @key ORDER BY r.adTime DESC;`r`n")
    } else { [void]$sb.Append((Get-OLogEmptySql)) }
    return $sb.ToString()
}

# ---------- istorija zapisa iz ucitanih redova (isti princip kao pretraga: uzastopne izmjene = jedna radnja) ----------
function Add-OLogHdrEvents($evs, $cur, $undo, [string]$srcIns, [string]$srcLast, [string]$srcUndo, [string]$key) {
    if ($null -ne $cur -and $cur.Rows.Count -gt 0) {
        $h = $cur.Rows[0]
        if ($h.Table.Columns.Contains('adTimeIns') -and $h['adTimeIns'] -isnot [System.DBNull]) {
            $x = New-OLogEv $srcIns 'N' ([datetime]$h['adTimeIns']) (Get-OLogInt $h['anUserIns']); $x.K = $key; [void]$evs.Add($x)
            if ($srcLast -and $h.Table.Columns.Contains('adTimeChg') -and $h['adTimeChg'] -isnot [System.DBNull] -and ([datetime]$h['adTimeChg'] - [datetime]$h['adTimeIns']).TotalSeconds -gt 2) {
                $y = New-OLogEv $srcLast 'U' ([datetime]$h['adTimeChg']) (Get-OLogInt $h['anUserChg']); $y.K = $key; [void]$evs.Add($y)
            }
        }
    }
    if ($null -ne $undo -and $undo.Columns.Contains('_dl_LastCh')) {
        foreach ($u in $undo.Rows) {
            if ($u['_dl_LastCh'] -is [System.DBNull]) { continue }
            $x = New-OLogEv $srcUndo (Get-OLogStr $u['_dl_TypeCh']).ToUpperInvariant() ([datetime]$u['_dl_LastCh']) (Get-OLogInt $u['_dl_UserCh']); $x.K = $key
            foreach ($p in @(@('acDocType', 'Vd'), @('acReceiver', 'T1'), @('acIssuer', 'T2'), @('acName2', 'N'), @('acSubject', 'T1'))) {
                if ($u.Table.Columns.Contains($p[0]) -and -not $x.($p[1])) { $x.($p[1]) = Get-OLogStr $u[$p[0]] }
            }
            if ($u.Table.Columns.Contains('anForPay') -and $u['anForPay'] -isnot [System.DBNull]) { $x.A = [double]$u['anForPay'] }
            elseif ($u.Table.Columns.Contains('anValue') -and $u['anValue'] -isnot [System.DBNull]) { $x.A = [double]$u['anValue'] }
            [void]$evs.Add($x)
        }
    }
}
function Add-OLogItemEvents($evs, $cur, $undo, [string]$srcAdd, [string]$srcUndo, [string]$key, $hdrIns) {
    if ($null -ne $undo -and $undo.Columns.Contains('_dl_LastCh')) {
        foreach ($u in $undo.Rows) {
            if ($u['_dl_LastCh'] -is [System.DBNull]) { continue }
            $x = New-OLogEv $srcUndo (Get-OLogStr $u['_dl_TypeCh']).ToUpperInvariant() ([datetime]$u['_dl_LastCh']) (Get-OLogInt $u['_dl_UserCh']); $x.K = $key
            if ($u.Table.Columns.Contains('anQId')) { $x.Q = Get-OLogInt $u['anQId'] }
            if ($u.Table.Columns.Contains('anNo')) { $x.Br = Get-OLogInt $u['anNo'] }
            if ($u.Table.Columns.Contains('acIdent')) { $x.Id = Get-OLogStr $u['acIdent'] }
            if ($u.Table.Columns.Contains('acName')) { $x.N = Get-OLogStr $u['acName'] }
            [void]$evs.Add($x)
        }
    }
    if ($srcAdd -and $null -ne $cur -and $cur.Columns.Contains('adTimeIns')) {
        foreach ($r in $cur.Rows) {
            if ($r['adTimeIns'] -is [System.DBNull]) { continue }
            $x = New-OLogEv $srcAdd 'N' ([datetime]$r['adTimeIns']) (Get-OLogInt $r['anUserIns']); $x.K = $key
            if ($r.Table.Columns.Contains('anQId')) { $x.Q = Get-OLogInt $r['anQId'] }
            if ($r.Table.Columns.Contains('anNo')) { $x.Br = Get-OLogInt $r['anNo'] }
            if ($r.Table.Columns.Contains('acIdent')) { $x.Id = Get-OLogStr $r['acIdent'] }
            if ($r.Table.Columns.Contains('acName')) { $x.N = Get-OLogStr $r['acName'] }
            [void]$evs.Add($x)
        }
    }
}
function Add-OLogPrintEvents($evs, $tbl, [string]$key) {
    if ($null -eq $tbl -or -not $tbl.Columns.Contains('adTime')) { return }
    foreach ($r in $tbl.Rows) {
        $x = New-OLogEv 'REPORT' (Get-OLogStr $r['acType']).ToUpperInvariant() ([datetime]$r['adTime']) (Get-OLogInt $r['anUserId'])
        $x.R = Get-OLogStr $r['acHostName']; $x.T1 = Get-OLogStr $r['acReport']; $x.T2 = Get-OLogStr $r['acName']; $x.K = $key
        [void]$evs.Add($x)
    }
}

# ---------- prozor ----------
function Show-OLogDetail($item) {
    if ($item -isnot [System.Data.DataRowView]) { return }
    if ($null -eq $state.OLConn -or $null -eq $state.OLog.Meta) { return }
    $w = New-WpfWindow $logDetailXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $oWin)
    $wa = Get-WindowWorkArea $oWin
    $w.Width = [Math]::Min($w.Width, $wa.Width - 40); $w.Height = [Math]::Min($w.Height, $wa.Height - 40)
    $g = @{ Win = $w; Grp = 0; Row = $null; Obj = $null; Kind = ''; Loading = $false; Data = $null; Hist = @{}; Chg = $null; Quick = $null; SelHist = 0; StartGrp = [int]$item['Grp'] }
    foreach ($n in @('LdNewer', 'LdPos', 'LdOlder', 'LdBadge', 'LdBadgeDot', 'LdBadgeText', 'LdTitle', 'LdSub', 'LdScroll', 'LdOpenDoc', 'LdOpenArt', 'LdInfo',
                     'LdChgCard', 'LdTech', 'LdChgTitle', 'LdChgHint', 'LdChg', 'LdChgNone', 'LdHistCard', 'LdHistTitle', 'LdHistHint', 'LdHist', 'LdHistNone',
                     'LdStatus', 'LdOnlyUser', 'LdOnlyObj', 'LdCopy', 'LdClose')) { $g[$n] = $w.FindName($n) }
    # kolone: promjene i istorija
    foreach ($c in @(@{ Path = 'Stavka'; Head = 'Zapis'; W = 1.5; Cell = 'CellWrap'; Hdr = 'HdrLeft' }, @{ Path = 'Polje'; Head = 'Polje'; W = 1.25; Cell = 'CellWrap'; Hdr = 'HdrLeft' },
                     @{ Path = 'Prije'; Head = 'Prije'; W = 1.6; Cell = 'CellWrap'; Hdr = 'HdrLeft'; Muted = $true }, @{ Path = 'Poslije'; Head = 'Poslije'; W = 1.6; Cell = 'CellWrap'; Hdr = 'HdrLeft'; Bold = $true })) {
        $col = New-TextColumn $c $w
        if ($c.Muted -or $c.Bold) {
            $st = New-Object System.Windows.Style([System.Windows.Controls.TextBlock], $w.FindResource('CellWrap'))
            if ($c.Muted) { $st.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.TextBlock]::ForegroundProperty, (New-Object System.Windows.DynamicResourceExtension('MutedBrush'))))) }
            if ($c.Bold) { $st.Setters.Add((New-Object System.Windows.Setter([System.Windows.Controls.TextBlock]::FontWeightProperty, [System.Windows.FontWeights]::SemiBold))) }
            $col.ElementStyle = $st
        }
        [void]$g.LdChg.Columns.Add($col)
    }
    foreach ($c in @(@{ Path = 'Vrijeme'; Head = 'Vrijeme'; W = 1.1; Cell = 'CellLeft'; Hdr = 'HdrLeft'; Fmt = 'dd.MM.yyyy HH:mm:ss' }, @{ Path = 'Korisnik'; Head = 'Korisnik'; W = 1.2; Cell = 'CellLeft'; Hdr = 'HdrLeft' },
                     @{ Path = 'Radnja'; Head = 'Radnja'; W = 0.8; Hdr = 'HdrLeft'; Badge = $true }, @{ Path = 'Opis'; Head = 'Šta je urađeno'; W = 4.0; Cell = 'CellWrap'; Hdr = 'HdrLeft' })) {
        if ($c.Badge) {
            $col = New-Object System.Windows.Controls.DataGridTemplateColumn
            $col.Header = $c.Head; $col.CellTemplate = $w.FindResource('LogBadgeCell'); $col.HeaderStyle = $w.FindResource($c.Hdr)
            $col.Width = New-Object System.Windows.Controls.DataGridLength($c.W, [System.Windows.Controls.DataGridLengthUnitType]::Star); $col.SortMemberPath = $c.Path
            [void]$g.LdHist.Columns.Add($col)
        } else { [void]$g.LdHist.Columns.Add((New-TextColumn $c $w)) }
    }
    $prev = $state.OLogDlg
    $state.OLogDlg = $g
    $g.LdNewer.Add_Click({ Move-OLogDetail -1 })
    $g.LdOlder.Add_Click({ Move-OLogDetail 1 })
    $g.LdTech.Add_Click({ Update-OLogChgView })
    $g.LdHist.Add_SelectionChanged({
        $x = $state.OLogDlg
        if ($null -eq $x -or $x.Loading) { return }
        $it = $x.LdHist.SelectedItem
        if ($it -is [System.Data.DataRowView]) { Show-OLogDetailChanges $x.Hist[[int]$it['Grp']] }
    })
    $g.LdOpenDoc.Add_Click({ $x = $state.OLogDlg; Open-OLogDoc ([string]$x.Row['Dokument']) $x.Win })
    $g.LdOpenArt.Add_Click({ $x = $state.OLogDlg; Show-OArticle ([string]$x.Row['Ident']).Trim() 'D' $state.OLConn $x.Win })
    $g.LdOnlyUser.Add_Click({ $x = $state.OLogDlg; $x.Quick = @{ What = 'Kor'; Val = ''; Uid = [int]$x.Row['KorisnikId'] }; $x.Win.Close() })
    $g.LdOnlyObj.Add_Click({
        $x = $state.OLogDlg
        $d = [string]$x.Row['Dokument']; $i = ([string]$x.Row['Ident']).Trim()
        $x.Quick = $(if ($d -match '^\d{2}-[0-9A-Z]{4}-\d{6,7}$') { @{ What = 'Doc'; Val = $d; Uid = -1 } } else { @{ What = 'Ident'; Val = $i; Uid = -1 } })
        $x.Win.Close()
    })
    $g.LdCopy.Add_Click({ Set-CerClipboard (Get-OLogDetailText $state.OLogDlg) 'opis radnje' })
    $g.LdClose.Add_Click({ $state.OLogDlg.Win.Close() })
    $w.Add_PreviewKeyDown({
        param($s, $e)
        $md = [System.Windows.Input.Keyboard]::Modifiers
        $k = $(if ($e.Key -eq [System.Windows.Input.Key]::System) { $e.SystemKey } else { $e.Key })
        if ($md -eq [System.Windows.Input.ModifierKeys]::Alt -and $k -eq 'Up') { Move-OLogDetail -1; $e.Handled = $true }
        elseif ($md -eq [System.Windows.Input.ModifierKeys]::Alt -and $k -eq 'Down') { Move-OLogDetail 1; $e.Handled = $true }
    })
    $w.Add_ContentRendered({ $x = $state.OLogDlg; if ($x.Grp -eq 0) { Update-OLogDetail $x.StartGrp } })
    try { [void]$w.ShowDialog() }
    finally { $state.OLogDlg = $prev }
    if ($null -ne $g.Quick) { $state.OLogQuick = $g.Quick; Invoke-Later $oWin { $qq = $state.OLogQuick; Set-OLogQuick $qq.What $qq.Val $qq.Uid } }
}
function Get-OLogGridGrps {
    $l = New-Object System.Collections.ArrayList
    foreach ($it in $olGrid.Items) { if ($it -is [System.Data.DataRowView]) { [void]$l.Add([int]$it['Grp']) } }
    return , $l
}
function Move-OLogDetail([int]$dir) {
    $g = $state.OLogDlg
    if ($null -eq $g -or $g.Loading) { return }
    $ids = Get-OLogGridGrps
    $i = $ids.IndexOf([int]$g.Grp)
    if ($i -lt 0) { return }
    $j = $i + $dir
    if ($j -lt 0 -or $j -ge $ids.Count) { return }
    Update-OLogDetail $ids[$j]
    try { $olGrid.SelectedIndex = $j; $olGrid.ScrollIntoView($olGrid.SelectedItem) } catch { }
}
function Set-OLogDetailBadge($g, [string]$radnja) {
    $hex = '#8E8E93'
    foreach ($k in $OLogKinds) { if ($k.R -contains $radnja) { $hex = $k.C } }
    if ($radnja -eq 'Odjava') { $hex = '#5E5CE6' } elseif ($radnja -eq 'Sistem') { $hex = '#AF52DE' }
    $c = [System.Windows.Media.ColorConverter]::ConvertFromString($hex)
    $g.LdBadgeDot.Fill = New-Object System.Windows.Media.SolidColorBrush($c)
    $g.LdBadge.Background = New-Object System.Windows.Media.SolidColorBrush([System.Windows.Media.Color]::FromArgb(0x2E, $c.R, $c.G, $c.B))
    $g.LdBadgeText.Text = $radnja
}
function Update-OLogDetail([int]$grp) {
    $g = $state.OLogDlg
    if ($null -eq $g -or $g.Loading) { return }
    $row = $null
    foreach ($it in $olGrid.Items) { if ($it -is [System.Data.DataRowView] -and [int]$it['Grp'] -eq $grp) { $row = $it; break } }
    if ($null -eq $row) { return }
    $g.Loading = $true
    try {
        $obj = $state.OLog.Groups[$grp]
        $g.Grp = $grp; $g.Row = $row; $g.Obj = $obj; $g.Kind = [string]$row['Kind']; $g.Data = $null; $g.Hist = @{}; $g.Chg = $null
        $ids = Get-OLogGridGrps
        $g.LdPos.Text = ([string]($ids.IndexOf($grp) + 1)) + ' / ' + [string]$ids.Count
        $g.LdNewer.IsEnabled = ($ids.IndexOf($grp) -gt 0); $g.LdOlder.IsEnabled = ($ids.IndexOf($grp) -lt $ids.Count - 1)
        Set-OLogDetailBadge $g ([string]$row['Radnja'])
        $g.LdTitle.Text = [string]$row['Opis']
        $from = [datetime]$row['Vrijeme']; $to = $(if ($row['Do'] -is [System.DBNull]) { $from } else { [datetime]$row['Do'] })
        $uid = [int]$row['KorisnikId']; $u = Get-OLogUser $uid
        $who = $(if ($uid -lt 0) { 'korisnik nije zabilježen' } else { $u.Name + $(if ($u.Login) { " ($($u.Login))" } else { '' }) })
        $when = $from.ToString('dd.MM.yyyy HH:mm:ss') + $(if (($to - $from).TotalSeconds -ge 1) { ' – ' + $to.ToString($(if ($to.Date -eq $from.Date) { 'HH:mm:ss' } else { 'dd.MM.yyyy HH:mm:ss' })) } else { '' })
        $g.LdSub.Text = $who + '  ·  ' + $when + $(if ([string]$row['Racunar']) { '  ·  računar ' + [string]$row['Racunar'] } else { '' })
        Update-OLogDetailInfo $g $row $obj $from $to
        $isDoc = (Test-OLogDocRow $row)
        Show-Visible $g.LdOpenDoc $isDoc
        Show-Visible $g.LdOpenArt ([bool]([string]$row['Ident']).Trim())
        $g.LdOnlyUser.IsEnabled = ($uid -ge 0)
        $g.LdOnlyObj.Content = $(if ($isDoc) { 'Sve o dokumentu' } else { 'Sve o artiklu' })
        $g.LdOnlyObj.IsEnabled = ($isDoc -or [bool]([string]$row['Ident']).Trim())
        Clear-OLogDetailGrids $g
        Set-Msg $g.LdStatus '' 'muted' -NoToast
        Read-OLogDetailData $g $row $obj $from $to
    }
    catch { Set-Msg $g.LdStatus ('Greška: ' + $_.Exception.Message) 'err' -NoToast }
    finally { $g.Loading = $false }
    # izabrana radnja u istoriji -> njene promjene (poslije punjenja, da SelectionChanged ne ide dok se puni)
    if ($g.SelHist -gt 0) {
        $sel = $g.SelHist; $g.SelHist = 0
        foreach ($it in $g.LdHist.Items) { if ($it -is [System.Data.DataRowView] -and [int]$it['Grp'] -eq $sel) { $g.LdHist.SelectedItem = $it; try { $g.LdHist.ScrollIntoView($it) } catch { }; break } }
    }
    try { $g.LdScroll.ScrollToTop() } catch { }
}
function Clear-OLogDetailGrids($g) {
    $g.LdChg.ItemsSource = $null; $g.LdHist.ItemsSource = $null; $g.Chg = $null
    Show-Visible $g.LdChgCard $true; Show-Visible $g.LdHistCard $true; Show-Visible $g.LdChg $true
    Show-Visible $g.LdChgNone $false; Show-Visible $g.LdHistNone $false
    $g.LdChgHint.Text = ''; $g.LdChgTitle.Text = 'Šta je promijenjeno'; $g.LdHistTitle.Text = 'Istorija zapisa'
    $g.LdHistHint.Text = 'Klik na red: iznad se prikaže šta je u toj radnji promijenjeno.'
}
function Update-OLogDetailInfo($g, $row, $obj, [datetime]$from, [datetime]$to) {
    Clear-ORepLogGrid $g.LdInfo
    $uid = [int]$row['KorisnikId']; $u = Get-OLogUser $uid
    Add-ORepLogRow $g.LdInfo 'Korisnik' $(if ($uid -lt 0) { 'nije zabilježen (Pantheon za ovu radnju ne čuva ko ju je uradio)' } else { $u.Name + $(if ($u.Login) { "   ·   prijava $($u.Login)" } else { '' }) + "   ·   Id $uid" + $(if ($u.Active -eq 'F') { '   ·   neaktivan' } else { '' }) })
    $dur = ($to - $from)
    Add-ORepLogRow $g.LdInfo 'Vrijeme' ($from.ToString('dd.MM.yyyy HH:mm:ss') + $(if ($dur.TotalSeconds -ge 1) { ' – ' + $to.ToString('dd.MM.yyyy HH:mm:ss') + ' (' + $(if ($dur.TotalMinutes -ge 1) { [string][int][Math]::Floor($dur.TotalMinutes) + ' min ' } else { '' }) + [string]$dur.Seconds + ' s)' } else { '' }))
    Add-ORepLogRow $g.LdInfo 'Radnja' ([string]$row['Radnja'] + $(if ([string]$row['Objekat']) { ' · ' + [string]$row['Objekat'] } else { '' }))
    Add-ORepLogRow $g.LdInfo 'Dokument' ([string]$row['Dokument'])
    Add-ORepLogRow $g.LdInfo 'Ident' ([string]$row['Ident'])
    Add-ORepLogRow $g.LdInfo 'Računar' ([string]$row['Racunar'])
    if ($obj.G) {
        $n = $obj.E.Count
        if ($n -gt 1) { Add-ORepLogRow $g.LdInfo 'Zapisa u radnji' ("$n (uzastopna snimanja istog korisnika na istom zapisu, razmak do $OLogGap s, su jedna radnja)") }
        if (@($obj.E | Where-Object { $_.S -eq 'MOVE_LAST' -or $_.S -eq 'CASH_LAST' }).Count -gt 0 -and @($obj.E | Where-Object { $_.S -like '*_UNDO' }).Count -eq 0) {
            Add-ORepLogRow $g.LdInfo 'Napomena' 'Za ovu izmjenu Pantheon nema red istorije (_Undo): vidi se samo ko je i kada zadnji mijenjao zapis, ne i stare vrijednosti. Tako izgledaju izmjene napravljene van Pantheona (npr. Cer IT, SQL skripta) ili kad istorija za tabelu nije dostupna.' 'WarnBrush'
        }
    } else {
        switch ($obj.S) {
            'EVENT' {
                Add-ORepLogRow $g.LdInfo 'Forma' $obj.T1
                Add-ORepLogRow $g.LdInfo 'Klasa forme' $obj.T2
                Add-ORepLogRow $g.LdInfo 'Izabrani zapis' $obj.K
                Add-ORepLogRow $g.LdInfo 'Kartica' $obj.T3
                Add-ORepLogRow $g.LdInfo 'Vrsta dokumenta' $obj.Vd
            }
            'REPORT' {
                Add-ORepLogRow $g.LdInfo 'Ispis' ($obj.T1 + $(if ($obj.T2) { ' – ' + $obj.T2 } else { '' }))
                Add-ORepLogRow $g.LdInfo 'Način' ("oznaka Pantheona '$($obj.Tp)' (P i S su dvije vrste ispisa u Dnevniku ispisa Pantheona)")
                Add-ORepLogRow $g.LdInfo 'Parametar' $obj.K
                Add-ORepLogRow $g.LdInfo 'Objekat' $obj.T3
            }
            'SYSLOG' { Add-ORepLogRow $g.LdInfo 'Oznaka' ($obj.Tp + $(if ($obj.T1) { ' · ' + $obj.T1 } else { '' })) }
            'DEL_KEY' {
                Add-ORepLogRow $g.LdInfo 'Tabela' $obj.T1
                Add-ORepLogRow $g.LdInfo 'Ključ' $obj.K
                Add-ORepLogRow $g.LdInfo 'Napomena' 'Pantheon za ovu tabelu bilježi samo kada je zapis obrisan (tPA_PrimaryKeyStringDeletes), bez korisnika i sadržaja.' 'WarnBrush'
            }
        }
    }
    Add-ORepLogRow $g.LdInfo 'Izvor (tabele Pantheona)' ([string]$row['Izvor'])
}
# ucitaj podatke za detalje (prema vrsti) i popuni promjene / istoriju
function Read-OLogDetailData($g, $row, $obj, [datetime]$from, [datetime]$to) {
    $m = $state.OLog.Meta; $conn = $state.OLConn
    $kind = $g.Kind
    $key = ([string]$row['Kljuc']).Trim()
    $wa = $from.AddDays(-31); $wb = $to.AddDays(31)
    $p = @{ '@key' = (New-OVarchar $key 200); '@qid' = @{ Type = [System.Data.SqlDbType]::Int; Value = [int]$row['QId'] }; '@cilj' = @{ Type = [System.Data.SqlDbType]::Int; Value = [int]$row['Cilj'] }
            '@wa' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $wa }; '@wb' = @{ Type = [System.Data.SqlDbType]::DateTime; Value = $wb } }
    $ctx = @{ Docs = @{}; Types = $(if ($null -ne $state.OLog.Res) { $state.OLog.Res.Ctx.Types } else { @{} }); UndoHdr = $false; UndoItem = $false; Ident = '' }
    $evs = New-Object System.Collections.ArrayList
    $chgOnly = $false
    $g.Sess = $null
    switch ($kind) {
        'DOC' {
            if ($key.Length -ne 13) { Hide-OLogDetailCards $g 'Ključ dokumenta nije poznat.'; return }
            $q = New-OLogDetailSql $m 'DOC'
            Invoke-OSql $conn $q.Sql $p 'table' 120
            $ds = $state.ORes
            $g.Data = @{ Kind = 'DOC'; Hdr = $ds.Tables[0]; HU = $ds.Tables[1]; Items = $ds.Tables[2]; IU = $ds.Tables[3]; ModeH = $q.ModeH; ModeI = $q.ModeI }
            $ctx.UndoHdr = [bool]$q.ModeH
            if ($ds.Tables[0].Rows.Count -gt 0) {
                $h = $ds.Tables[0].Rows[0]
                $ctx.Docs[$key] = @{ Type = (Get-OLogStr $h['acDocType']); Recv = (Get-OLogStr $h['acReceiver']); Iss = (Get-OLogStr $h['acIssuer']); Amt = $(if ($h['anForPay'] -is [System.DBNull]) { $null } else { [double]$h['anForPay'] }); Flags = $null }
                $rd = $state.OLog.Res.Ctx.Docs[$key]; if ($null -ne $rd) { $ctx.Docs[$key].Flags = $rd.Flags }
            }
            Add-OLogHdrEvents $evs $ds.Tables[0] $ds.Tables[1] 'MOVE_INS' 'MOVE_LAST' 'MOVE_UNDO' $key
            Add-OLogItemEvents $evs $ds.Tables[2] $ds.Tables[3] 'MOVEITEM_ADD' 'MOVEITEM_UNDO' $key $null
            Add-OLogPrintEvents $evs $ds.Tables[4] $key
            if ($ds.Tables.Count -gt 5 -and $ds.Tables[5].Columns.Contains('_dl_LastCh')) {
                foreach ($r in $ds.Tables[5].Rows) { $x = New-OLogEv 'MOVECASH_UNDO' (Get-OLogStr $r['_dl_TypeCh']).ToUpperInvariant() ([datetime]$r['_dl_LastCh']) (Get-OLogInt $r['_dl_UserCh']); $x.K = $key; [void]$evs.Add($x) }
            }
            $notes = New-Object System.Collections.ArrayList
            if (-not $q.ModeH) { [void]$notes.Add('istorija zaglavlja nije dostupna (indeks)') } elseif ($q.ModeH -eq 'time') { [void]$notes.Add('istorija zaglavlja: ±31 dan od radnje') }
            if (-not $q.ModeI) { [void]$notes.Add('istorija stavki nije dostupna (indeks)') } elseif ($q.ModeI -eq 'time') { [void]$notes.Add('istorija stavki: ±31 dan od radnje') }
            [void]$notes.Add("ispisi: do $OLogRpDays dana od kreiranja")
            $g.LdHistTitle.Text = 'Istorija dokumenta ' + (ConvertTo-OLogView $key)
            $g.LdHistHint.Text = 'Sve radnje nad dokumentom (kreiranje, izmjene zaglavlja i stavki, plaćanje, ispisi). Klik na red: iznad se prikaže šta je u toj radnji promijenjeno.  (' + ($notes -join '; ') + ')'
        }
        'CASH' {
            Invoke-OSql $conn (New-OLogDetailSql $m 'CASH').Sql $p 'table' 60
            $ds = $state.ORes
            $g.Data = @{ Kind = 'CASH'; Hdr = $ds.Tables[0]; HU = $ds.Tables[1]; Items = $ds.Tables[2]; IU = $ds.Tables[3] }
            Add-OLogHdrEvents $evs $ds.Tables[0] $ds.Tables[1] 'CASH_INS' 'CASH_LAST' 'CASH_UNDO' $key
            Add-OLogItemEvents $evs $null $ds.Tables[3] '' 'CASHITEM_UNDO' $key $null
            $g.LdHistTitle.Text = 'Istorija blagajničkog dokumenta ' + (ConvertTo-OLogView $key)
        }
        'SUBJ' {
            Invoke-OSql $conn (New-OLogDetailSql $m 'SUBJ').Sql $p 'table' 60
            $ds = $state.ORes
            $g.Data = @{ Kind = 'SUBJ'; Hdr = $ds.Tables[0]; HU = $ds.Tables[1] }
            Add-OLogHdrEvents $evs $ds.Tables[0] $ds.Tables[1] 'SUBJ_INS' '' 'SUBJ_UNDO' $key
            $g.LdHistTitle.Text = "Istorija subjekta $key"
        }
        'CONTACT' {
            Invoke-OSql $conn (New-OLogDetailSql $m 'CONTACT').Sql $p 'table' 60
            $ds = $state.ORes
            $g.Data = @{ Kind = 'CONTACT'; Hdr = $ds.Tables[0]; HU = $ds.Tables[1] }
            $ck = [string][int]$row['Cilj']
            Add-OLogHdrEvents $evs $ds.Tables[0] $ds.Tables[1] 'CONTACT_INS' '' 'CONTACT_UNDO' $key
            foreach ($x in $evs) { $x.C = [int]$row['Cilj']; $x.K = $key; if ($ds.Tables[0].Rows.Count -gt 0) { $c0 = $ds.Tables[0].Rows[0]; $x.N = Format-OLogName ((Get-OLogStr $c0['acName']) + ' ' + (Get-OLogStr $c0['acSurname'])); $x.T1 = Get-OLogStr $c0['acSubject'] } }
            $g.LdHistTitle.Text = 'Istorija kontakta / korisnika'
        }
        'AUTHO' {
            $q = New-OLogDetailSql $m 'AUTHO'
            if (-not $q.Ok) { Hide-OLogDetailCards $g $q.Why; return }
            $p['@wa'].Value = $from.AddSeconds(-5); $p['@wb'].Value = $to.AddSeconds(5)
            Invoke-OSql $conn $q.Sql $p 'table' 120
            $ds = $state.ORes
            $names = @{}; foreach ($r in $ds.Tables[2].Rows) { $names[(Get-OLogStr $r['acFunction'])] = Get-OLogStr $r['acName'] }
            $g.Data = @{ Kind = 'AUTHO'; Cur = $ds.Tables[0]; Undo = $ds.Tables[1]; Names = $names }
            $chgOnly = $true
        }
        'ART' {
            Invoke-OSql $conn (New-OLogArtSql $m) $p 'table' 60
            $ds = $state.ORes
            if ($ds.Tables[0].Rows.Count -gt 0) {
                $a = $ds.Tables[0].Rows[0]
                if ($a['adTimeIns'] -isnot [System.DBNull]) { $x = New-OLogEv 'ART_INS' 'N' ([datetime]$a['adTimeIns']) (Get-OLogInt $a['anUserIns']); $x.K = $key; $x.N = Get-OLogStr $a['acName']; [void]$evs.Add($x) }
                if ($a['adTimeChg'] -isnot [System.DBNull] -and ($a['adTimeIns'] -is [System.DBNull] -or ([datetime]$a['adTimeChg'] - [datetime]$a['adTimeIns']).TotalSeconds -gt 2)) {
                    $x = New-OLogEv 'ART_LAST' 'U' ([datetime]$a['adTimeChg']) (Get-OLogInt $a['anUserChg']); $x.K = $key; $x.N = Get-OLogStr $a['acName']; [void]$evs.Add($x)
                }
            }
            if ($ds.Tables[1].Columns.Contains('acWarehouse')) {
                foreach ($r in $ds.Tables[1].Rows) {
                    if ($r['adTimeChg'] -is [System.DBNull]) { continue }
                    if ($r['adTimeIns'] -isnot [System.DBNull] -and ([datetime]$r['adTimeChg'] - [datetime]$r['adTimeIns']).TotalSeconds -le 2) { continue }
                    $x = New-OLogEv 'PRICE_LAST' 'U' ([datetime]$r['adTimeChg']) (Get-OLogInt $r['anUserChg']); $x.K = $key; $x.T1 = Get-OLogStr $r['acWarehouse']
                    $x.A = $(if ($r['anRTPrice'] -is [System.DBNull]) { $null } else { [double]$r['anRTPrice'] }); [void]$evs.Add($x)
                }
            }
            $g.LdHistTitle.Text = "Artikal $key"
            $g.LdHistHint.Text = 'Pantheon ne čuva istoriju šifarnika artikala: vidi se ko je kreirao artikal, ko ga je zadnji mijenjao i zadnja izmjena cijene po objektima.'
            Show-Visible $g.LdChgCard $false
        }
        'ORDER' {
            Invoke-OSql $conn (New-OLogOrderSql $m) $p 'table' 60
            $ds = $state.ORes
            Add-OLogHdrEvents $evs $ds.Tables[0] $null 'ORDER_INS' 'ORDER_LAST' '' $key
            foreach ($x in $evs) { if ($ds.Tables[0].Rows.Count -gt 0) { $o = $ds.Tables[0].Rows[0]; $x.Vd = Get-OLogStr $o['acDocType']; $x.T1 = Get-OLogStr $o['acReceiver']; if ($o['anForPay'] -isnot [System.DBNull]) { $x.A = [double]$o['anForPay'] } } }
            Add-OLogPrintEvents $evs $ds.Tables[1] $key
            $g.LdHistTitle.Text = 'Istorija narudžbenice ' + (ConvertTo-OLogView $key)
            $g.LdHistHint.Text = "Pantheon ne čuva istoriju narudžbenica: vidi se kreiranje, zadnja izmjena i ispisi (do $OLogRpDays dana od kreiranja)."
            Show-Visible $g.LdChgCard $false
        }
        { $_ -in @('DOCTYPE', 'AUTHOFUNC', 'GROUPPROF', 'PARAM') } {
            $q = New-OLogDetailSql $m $kind
            if (-not $q.Ok) { Hide-OLogDetailCards $g $q.Why; return }
            $pt = $(if ($kind -eq 'PARAM') { $key } else { '' })
            $p['@wa'].Value = $from.AddSeconds(-5)
            Invoke-OSql $conn (New-OLogGenericSql $m $q $pt) $p 'table' 120
            $ds = $state.ORes
            $g.Data = @{ Kind = 'GEN'; Cur = $ds.Tables[0]; Undo = $ds.Tables[1]; Ids = $(if ($kind -eq 'GROUPPROF') { @('acChild') } else { @() }) }
            $chgOnly = $true
        }
        default {
            Hide-OLogDetailCards $g ''
            return
        }
    }
    Show-Visible $g.LdHistCard (-not $chgOnly)
    if ($chgOnly) {
        Show-OLogDetailChanges ([pscustomobject]@{ G = $kind; K = $key; U = [int]$row['KorisnikId']; From = $from; To = $to; E = @() })
        return
    }
    # istorija: iste radnje kao u pretrazi
    $gr = Group-OLogEvents (Sort-OLogEv $evs)
    $dt = New-Object System.Data.DataTable
    foreach ($c in @(@('Vrijeme', [datetime]), @('Korisnik', [string]), @('Radnja', [string]), @('Opis', [string]), @('Grp', [int]))) { [void]$dt.Columns.Add($c[0], $c[1]) }
    $n = 0; $match = 0; $uid = [int]$row['KorisnikId']
    foreach ($o in @($gr.Order) + @($gr.Singles)) {
        $n++
        $fm = Format-OLogAny $o $ctx
        $t0 = $(if ($o.G) { $o.From } else { $o.T }); $t1 = $(if ($o.G) { $o.To } else { $o.T })
        $u = Get-OLogUser ([int]$o.U)
        [void]$dt.Rows.Add(@($t0, $(if ($o.U -lt 0) { '—' } else { $u.Name }), $fm.Radnja, $fm.Opis, $n))
        $g.Hist[$n] = $o
        if ($match -eq 0 -and $o.G -and $o.U -eq $uid -and $t0 -le $to.AddSeconds(3) -and $t1 -ge $from.AddSeconds(-3)) { $match = $n }
    }
    $dt.DefaultView.Sort = 'Vrijeme DESC'
    $g.LdHist.ItemsSource = $dt.DefaultView
    if ($n -eq 0) { Show-Visible $g.LdHistNone $true; $g.LdHistNone.Text = 'Nema zapisa u istoriji.' }
    if ($match -gt 0) { $g.SelHist = $match }
    elseif ($obj.G) { Show-OLogDetailChanges $obj }
    else { Show-Visible $g.LdChgCard $false }
}
function Hide-OLogDetailCards($g, [string]$why) {
    Show-Visible $g.LdChgCard $false; Show-Visible $g.LdHistCard $false
    if ($why) { Set-Msg $g.LdStatus $why 'muted' -NoToast }
}
# promjene jedne radnje (staro -> novo) u tabeli "Sta je promijenjeno"
function Show-OLogDetailChanges($sess) {
    $g = $state.OLogDlg
    if ($null -eq $g -or $null -eq $sess) { return }
    Show-Visible $g.LdChgCard $true
    $out = New-Object System.Collections.ArrayList
    $a = $sess.From.AddSeconds(-2); $b = $sess.To.AddSeconds(2); $u = [int]$sess.U
    $hint = ''
    $d = $g.Data
    $evS = @(if ($sess.E) { foreach ($x in $sess.E) { $x.S } })
    if ($null -eq $d) { return }
    switch ($d.Kind) {
        'DOC' {
            $isNew = ($evS -contains 'MOVE_INS')
            $onlyLast = ($evS.Count -gt 0 -and @($evS | Where-Object { $_ -ne 'MOVE_LAST' -and $_ -ne 'REPORT' }).Count -eq 0)
            if ($evS -contains 'REPORT' -and $evS.Count -eq 1) { $hint = 'Ispis ne mijenja podatke.' }
            elseif ($onlyLast) { $hint = 'Za ovu izmjenu nema reda u istoriji Pantheona (izmjena van Pantheona, npr. Cer IT ili SQL, ili istorija nije dostupna) - stare vrijednosti nisu sačuvane.' }
            else {
                if (-not $isNew) { [void](Get-OLogChanges $d.HU $d.Hdr @() $a $b $u { param($r) 'Zaglavlje' } $out) }
                $idc = $(if ($null -ne $d.IU -and $d.IU.Columns.Contains('anQId') -and $d.Items.Columns.Contains('anQId')) { @('anQId') } else { @('anNo') })
                [void](Get-OLogChanges $d.IU $d.Items $idc $a $b $u { param($r) Get-OLogItemLabel $r } $out)
                # stavke dodane u ovoj radnji
                $nAdd = 0
                if ($null -ne $d.Items -and $d.Items.Columns.Contains('adTimeIns')) {
                    foreach ($r in $d.Items.Rows) {
                        if ($r['adTimeIns'] -is [System.DBNull]) { continue }
                        $t = [datetime]$r['adTimeIns']
                        if ($t -ge $a -and $t -le $b -and ($u -lt 0 -or (Get-OLogInt $r['anUserIns']) -eq $u)) {
                            $nAdd++
                            [void]$out.Add(@{ Stavka = (Get-OLogItemLabel $r); Polje = '(dodano)'; Prije = ''; Poslije = (Get-OLogRowSummary $r); Teh = $false; Col = '' })
                        }
                    }
                }
                $hint = $(if ($isNew) { 'Kreiranje dokumenta: dodane stavke i izmjene stavki tokom unosa (preračun zaglavlja se ne prikazuje).' } else { 'Prije = vrijednost prije ove radnje, Poslije = vrijednost poslije nje.' })
                if (-not $d.ModeH -or -not $d.ModeI) { $hint += ' Dio istorije nije dostupan (nema indeksa u tabeli istorije).' }
            }
        }
        'CASH' {
            [void](Get-OLogChanges $d.HU $d.Hdr @() $a $b $u { param($r) 'Zaglavlje' } $out)
            [void](Get-OLogChanges $d.IU $d.Items @('anNo') $a $b $u { param($r) Get-OLogItemLabel $r } $out)
            $hint = 'Prije = vrijednost prije ove radnje, Poslije = vrijednost poslije nje.'
        }
        'SUBJ' { [void](Get-OLogChanges $d.HU $d.Hdr @() $a $b $u { param($r) 'Subjekat ' + (Get-OLogStr $r['acSubject']) } $out); $hint = 'Prije = vrijednost prije ove radnje, Poslije = vrijednost poslije nje.' }
        'CONTACT' { [void](Get-OLogChanges $d.HU $d.Hdr @() $a $b $u { param($r) Format-OLogName ((Get-OLogStr $r['acName']) + ' ' + (Get-OLogStr $r['acSurname'])) } $out); $hint = 'Lozinka i PIN se ne prikazuju.' }
        'AUTHO' {
            $nm = $d.Names
            [void](Get-OLogChanges $d.Undo $d.Cur @('acFunction') $a $b $u { param($r) $f = Get-OLogStr $r['acFunction']; $f + $(if ($nm[$f]) { ' – ' + $nm[$f] } else { '' }) } $out)
            $hint = 'Prava korisnika ' + (Get-OLogUser ([int]$g.Row['Cilj'])).Name + ' po funkcijama Pantheona.'
        }
        'GEN' {
            [void](Get-OLogChanges $d.Undo $d.Cur $d.Ids $a $b $u { param($r) if ($r.Table.Columns.Contains('acChild')) { Get-OLogStr $r['acChild'] } elseif ($r.Table.Columns.Contains('acName')) { Get-OLogStr $r['acName'] } else { 'Zapis' } } $out)
            foreach ($o in $out) { if ($o.Col -and $o.Teh -and $o.Col -notmatch $OLogTechRe) { $o.Teh = $false } }     # podesavanja: sva polja su bitna
        }
    }
    $dt = New-Object System.Data.DataTable
    foreach ($c in @('Stavka', 'Polje', 'Prije', 'Poslije')) { [void]$dt.Columns.Add($c, [string]) }
    [void]$dt.Columns.Add('Teh', [bool])
    foreach ($o in $out) { [void]$dt.Rows.Add(@([string]$o.Stavka, [string]$o.Polje, [string]$o.Prije, [string]$o.Poslije, [bool]$o.Teh)) }
    $g.Chg = $dt
    $when = $sess.From.ToString('dd.MM.yyyy HH:mm:ss')
    $g.LdChgTitle.Text = 'Šta je promijenjeno  ·  ' + $when + $(if ($u -ge 0) { '  ·  ' + (Get-OLogUser $u).Name } else { '' })
    $g.LdChgHint.Text = $hint
    Update-OLogChgView
}
function Update-OLogChgView {
    $g = $state.OLogDlg
    if ($null -eq $g -or $null -eq $g.Chg) { return }
    $v = $g.Chg.DefaultView
    $tech = ($g.LdTech.IsChecked -eq $true)
    $v.RowFilter = $(if ($tech) { '' } else { 'Teh = false' })
    $g.LdChg.ItemsSource = $v
    $nTech = @($g.Chg.Select('Teh = true')).Count
    $g.LdTech.Content = 'i tehnička polja' + $(if ($nTech -gt 0) { " ($nTech)" } else { '' })
    $g.LdTech.IsEnabled = ($nTech -gt 0)
    $empty = ($v.Count -eq 0)
    Show-Visible $g.LdChg (-not $empty)
    Show-Visible $g.LdChgNone $empty
    if ($empty) {
        $g.LdChgNone.Text = $(if ($g.Chg.Rows.Count -gt 0) { 'Promijenjena su samo polja koja Pantheon sam preračunava - uključi "i tehnička polja".' }
                              elseif ($g.LdChgHint.Text) { 'Nema sačuvanih promjena vrijednosti za ovu radnju.' } else { 'Nema sačuvanih promjena vrijednosti za ovu radnju.' })
    }
}
function Get-OLogDetailText($g) {
    if ($null -eq $g -or $null -eq $g.Row) { return '' }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine((Get-OLogRowText $g.Row))
    if ($null -ne $g.Chg) {
        $tech = ($g.LdTech.IsChecked -eq $true)
        foreach ($r in $g.Chg.Rows) {
            if (-not $tech -and [bool]$r['Teh']) { continue }
            [void]$sb.AppendLine('  ' + [string]$r['Stavka'] + ' – ' + [string]$r['Polje'] + ': ' + $(if ([string]$r['Prije']) { [string]$r['Prije'] } else { '(prazno)' }) + ' → ' + $(if ([string]$r['Poslije']) { [string]$r['Poslije'] } else { '(prazno)' }))
        }
    }
    return $sb.ToString().TrimEnd()
}
