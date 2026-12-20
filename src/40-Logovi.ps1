# =====================================================================
#  OPERACIJE - LOGOVI PANTHEONA (3.55.0)
# =====================================================================
# Ko je (ime i prezime iz tHE_SetSubjContact) sta uradio u Pantheonu - iz zapisa koje Pantheon vec vodi:
#   - prijave / odjave / nadogradnja: tPA_SysLog (acType I / O / U)
#   - otvaranja (forma, dokument, artikal, subjekat, pregled ispisa): tPA_sysLogEvents (Dnevnik dogadjaja)
#   - ispisi: tPA_ReportLog (naziv iz tPA_Reports; acParameters = kljuc dokumenta, npr. 2630040005249 = 26-3004-005249)
#   - novi zapisi: adTimeIns / anUserIns (tHE_Move, tHE_Order, tHE_SetItem, tHE_SetSubj, tHE_CashReg, tHE_AcctTrans)
#   - izmjene i brisanja sa starim vrijednostima: _Undo tabele. Pantheon ih puni okidacima: _dl_LastCh = kada,
#     _dl_TypeCh = U (izmjena) / D (brisanje), _dl_UserCh = ko. Red istorije cuva STARE vrijednosti; nove su u sljedecem
#     redu istog zapisa ili u samoj tabeli. Okidac radi samo za Pantheon: izmjena iz Cer IT-a / SQL-a se vidi samo kao
#     zadnja izmjena (adTimeChg / anUserChg), bez starih vrijednosti.
#   - obrisani dokumenti / artikli / subjekti: tPA_PrimaryKeyStringDeletes (kada; ko - iz istorije, ako postoji)
# Velike tabele istorije (tHE_Move_UNDO, tHE_MoveItem_Undo - desetine miliona redova) se nikad ne citaju cijele: samo po
# vremenu ili po kljucu dokumenta, i to samo ako postoji takav indeks (provjera iz kataloga: LogMeta.sql). Male tabele
# istorije se citaju po periodu. Svaki izvor je poseban dio upita (TRY / CATCH): greska jednog ne obara ostale.
# Uzastopne izmjene istog korisnika na istom zapisu (razmak do 2 minuta) su JEDNA radnja (npr. unos dokumenta sa
# stavkama), sa recenicom sta je uradjeno. Sve je citanje (WITH (NOLOCK)), bez transakcija; upit se moze ponistiti.
$sqlLogMeta  = Get-CerText 'sql\LogMeta.sql'
$sqlLogUsers = Get-CerText 'sql\LogKorisnici.sql'

$olCmbPeriod = $oWin.FindName('CmbPeriodOL'); $olPeriodInfo = $oWin.FindName('PeriodInfoOL')
$olPnlFrom = $oWin.FindName('PnlFromOL'); $olPnlTo = $oWin.FindName('PnlToOL'); $olFrom = $oWin.FindName('TxtFromOL'); $olTo = $oWin.FindName('TxtToOL')
$olUser = $oWin.FindName('CmbUserOL'); $olDoc = $oWin.FindName('TxtDocOL'); $olIdent = $oWin.FindName('TxtIdentOL')
$olBtnFind = $oWin.FindName('BtnFindOL'); $olBtnClear = $oWin.FindName('BtnClearOL')
$olSearch = $oWin.FindName('TxtSearchOL'); $olChips = $oWin.FindName('ChipsOL'); $olGrid = $oWin.FindName('GridOL')
$olCount = $oWin.FindName('CountOL'); $olStatus = $oWin.FindName('StatusOL'); $olSrc = $oWin.FindName('SrcInfoOL')
$olBtnDetail = $oWin.FindName('BtnDetailOL')

$OLogMax       = 2000      # najvise zapisa po izvoru (najnoviji)
$OLogMaxDocs   = 1500      # najvise dokumenata ciju istoriju izmjena citamo (zadnje mijenjani)
$OLogGap       = 120       # sekundi: uzastopne izmjene istog korisnika na istom zapisu = jedna radnja
$OLogSmallPages = 25600    # mala tabela istorije (do ~200 MB) se cita po periodu; veca samo po kljucu / vremenu (indeks)
$OLogEvDays    = 31        # otvaranja uz korisnika / dokument / ident: najvise 31 dan (dnevnik nema indeks po korisniku)
$OLogRpDays    = 120       # ispisi jednog dokumenta: do 120 dana od kreiranja (kolona sa kljucem dokumenta nema indeks)
$OLogAllUsers  = 'Svi korisnici'
# vrste radnji (oznake u tabeli i dugmad za filter): R = vrijednosti kolone Radnja; C = boja tacke (ista kao u LogBadgeCell)
$OLogKinds = @(
    @{ Key = 'Izmjena';   T = 'Izmjene';          C = '#FF9F0A'; R = @('Izmjena');   D = 'Izmjene zapisa (dokument, stavke, subjekat, korisnik, prava...)' },
    @{ Key = 'Novo';      T = 'Novo';             C = '#30D158'; R = @('Novo');      D = 'Novi dokumenti, artikli, subjekti, blagajna, nalozi' },
    @{ Key = 'Brisanje';  T = 'Brisanja';         C = '#FF453A'; R = @('Brisanje');  D = 'Obrisani dokumenti, stavke, artikli, subjekti' },
    @{ Key = 'Ispis';     T = 'Ispisi';           C = '#0A84FF'; R = @('Ispis');     D = 'Ispisi (štampa / izvoz) iz Pantheona' },
    @{ Key = 'Otvaranje'; T = 'Otvaranja';        C = '#8E8E93'; R = @('Otvaranje'); D = 'Otvorene forme, dokumenti, artikli i pregledi ispisa (Dnevnik događaja)' },
    @{ Key = 'Prijava';   T = 'Prijave i odjave'; C = '#64D2FF'; R = @('Prijava', 'Odjava', 'Sistem'); D = 'Prijave u Pantheon, odjave i nadogradnja' }
)
$OLogKindsDefault = 'Izmjena,Novo,Brisanje,Ispis,Prijava'
# izvor -> grupa (uzastopni zapisi iste grupe, zapisa i korisnika = jedna radnja)
$OLogGrpOf = @{
    MOVE_INS = 'DOC'; MOVE_UNDO = 'DOC'; MOVE_LAST = 'DOC'; MOVEITEM_UNDO = 'DOC'; MOVEITEM_ADD = 'DOC'; MOVEITEM_LAST = 'DOC'
    MOVECASH_UNDO = 'DOC'; INSTPAY_UNDO = 'DOC'
    CASH_INS = 'CASH'; CASH_LAST = 'CASH'; CASH_UNDO = 'CASH'; CASHITEM_UNDO = 'CASH'
    SUBJ_INS = 'SUBJ'; SUBJ_UNDO = 'SUBJ'; CONTACT_UNDO = 'CONTACT'; CONTACT_INS = 'CONTACT'; AUTHO_UNDO = 'AUTHO'; GROUPPROF_UNDO = 'GROUPPROF'
    AUTHOFUNC_UNDO = 'AUTHOFUNC'; DOCTYPE_UNDO = 'DOCTYPE'; PARAM_UNDO = 'PARAM'
}
# izvor -> tabela Pantheona (u detaljima: odakle je zapis)
$OLogTabOf = @{
    SYSLOG = 'tPA_SysLog'; EVENT = 'tPA_sysLogEvents'; REPORT = 'tPA_ReportLog'
    MOVE_INS = 'tHE_Move'; MOVE_LAST = 'tHE_Move'; MOVE_UNDO = 'tHE_Move_UNDO'; MOVEITEM_UNDO = 'tHE_MoveItem_Undo'; MOVEITEM_ADD = 'tHE_MoveItem'
    MOVEITEM_LAST = 'tHE_MoveItem'; MOVECASH_UNDO = 'tHE_MoveCash_Undo'; INSTPAY_UNDO = 'tHE_MoveInstPay_Undo'
    ORDER_INS = 'tHE_Order'; ORDER_LAST = 'tHE_Order'; ART_INS = 'tHE_SetItem'; ART_LAST = 'tHE_SetItem'; PRICE_LAST = 'tHE_SetItemPriceForWrh'
    SUBJ_INS = 'tHE_SetSubj'; SUBJ_UNDO = 'tHE_SetSubj_Undo'; CONTACT_UNDO = 'tHE_SetSubjContact_Undo'; CONTACT_INS = 'tHE_SetSubjContact'; AUTHO_UNDO = 'tPA_UserAutho_Undo'
    GROUPPROF_UNDO = 'tPA_UserGroupProfile_Undo'; AUTHOFUNC_UNDO = 'tPA_SetAuthoFunc_Undo'; DOCTYPE_UNDO = 'tPA_SetDocType_Undo'
    CASH_INS = 'tHE_CashReg'; CASH_LAST = 'tHE_CashReg'; CASH_UNDO = 'tHE_CashReg_Undo'; CASHITEM_UNDO = 'tHE_CashRegItem_Undo'
    ACCT_INS = 'tHE_AcctTrans'; ACCT_LAST = 'tHE_AcctTrans'; DEL_KEY = 'tPA_PrimaryKeyStringDeletes'
}
# naziv izvora u porukama (ogranicenje broja zapisa, greske)
$OLogSrcName = @{
    SYSLOG = 'Prijave i odjave'; EVENT = 'Otvaranja'; REPORT = 'Ispisi'; DOCS = 'Dokumenti za istoriju izmjena'; DOCS_USER = 'Dokumenti korisnika'
    DOCS_DEL = 'Obrisani dokumenti'; DOCS_FLAGS = 'Kupac / dobavljač dokumenata'; DOC_RANGE = 'Period dokumenta'; ITEMS_QID = 'Stavke dokumenata'
    ITEMS_QID_DEL = 'Obrisane stavke'; MOVE_INS = 'Novi dokumenti'; MOVE_LAST = 'Zadnje izmjene dokumenata'; MOVE_UNDO = 'Istorija zaglavlja dokumenata'
    MOVEITEM_UNDO = 'Istorija stavki dokumenata'; MOVEITEM_ADD = 'Dodane stavke'; MOVEITEM_LAST = 'Zadnje izmjene stavki'
    MOVECASH_UNDO = 'Istorija plaćanja na dokumentima'; INSTPAY_UNDO = 'Istorija rata plaćanja'; ORDER_INS = 'Nove narudžbenice'
    ORDER_LAST = 'Izmjene narudžbenica'; ART_INS = 'Novi artikli'; ART_LAST = 'Izmjene artikala'; PRICE_LAST = 'Cijene artikla po objektima'
    SUBJ_INS = 'Novi subjekti'; SUBJ_UNDO = 'Istorija subjekata'; CONTACT_UNDO = 'Istorija kontakata i korisnika'; AUTHO_UNDO = 'Istorija prava korisnika'
    AUTHOFUNC_UNDO = 'Istorija funkcija ovlašćenja'; GROUPPROF_UNDO = 'Istorija prava grupa'; DOCTYPE_UNDO = 'Istorija vrsta dokumenata'
    PARAM_UNDO = 'Istorija parametara'; CASH_INS = 'Novi blagajnički dokumenti'; CASH_LAST = 'Izmjene blagajne'; CASH_UNDO = 'Istorija blagajne'
    CASHITEM_UNDO = 'Istorija stavki blagajne'; ACCT_INS = 'Novi nalozi za knjiženje'; ACCT_LAST = 'Izmjene naloga za knjiženje'; DEL_KEY = 'Obrisani zapisi'
}
$OLogParamName = @{ tPA_SysParam = 'sistemski parametri'; tPA_SysParamSys = 'sistemska podešavanja (verzija, licenca)'; tHE_SetParam = 'parametri robnog poslovanja'; tDE_SetParam = 'parametri finansija' }
$OLogNfi = New-Object System.Globalization.NumberFormatInfo
$OLogNfi.NumberGroupSeparator = '.'; $OLogNfi.NumberDecimalSeparator = ','
$OLogTi = $(try { [System.Globalization.CultureInfo]::GetCultureInfo('sr-Latn-ME').TextInfo } catch { [System.Globalization.CultureInfo]::InvariantCulture.TextInfo })
$state.OLog = @{ Meta = $null; MetaKey = ''; Users = @{}; UserByLabel = @{}; Kinds = @{}; Chips = @{}; Groups = @{}; Res = $null; Filter = $null
                 Inited = $false; UsersKey = ''; Timer = $null; ChipAll = $null }
$state.OLConn = $null

# ---------- pomocne: tekst, brojevi, imena ----------
function Get-OLogStr($v) { if ($null -eq $v -or $v -is [System.DBNull]) { return '' }; return ([string]$v).Trim() }
function Get-OLogInt($v) { if ($null -eq $v -or $v -is [System.DBNull]) { return -1 }; try { return [int]$v } catch { return -1 } }
function Format-OLogNum($v, [int]$dec = 2) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return '' }
    $d = 0.0
    try { $d = [double]$v } catch { return [string]$v }
    $fmt = '#,##0.' + ('0' * $dec)
    return $d.ToString($fmt, $OLogNfi)
}
# kolicina / cijena: do 4 decimale, bez suvisnih nula (12 / 12,5 / 0,3333)
function Format-OLogQty($v) {
    if ($null -eq $v -or $v -is [System.DBNull]) { return '' }
    try { return ([double]$v).ToString('#,##0.####', $OLogNfi) } catch { return [string]$v }
}
# ime iz Pantheona: SVA VELIKA (ili sva mala) slova -> Prvo Veliko; mijesana se ne diraju
function Format-OLogName([string]$s) {
    $s = ($s -replace '\s+', ' ').Trim()
    if (-not $s) { return '' }
    if ($s -ceq $s.ToUpperInvariant() -or $s -ceq $s.ToLowerInvariant()) { $s = $OLogTi.ToTitleCase($s.ToLowerInvariant()) }
    return $s
}
# kljuc dokumenta (13 znakova) -> broj kako ga Pantheon prikazuje: 2630040005249 -> 26-3004-005249
function ConvertTo-OLogView([string]$k) {
    $k = $k.Trim()
    if ($k -match '^(\d{2})([0-9A-Z]{4})(\d{7})$') {
        $n = $Matches[3]
        if ($n.StartsWith('0')) { $n = $n.Substring(1) }
        return $Matches[1] + '-' + $Matches[2] + '-' + $n
    }
    return $k
}
# bosanski broj: 1 stavka, 2-4 stavke, 5+ stavki (11-14 kao 5+)
function Get-OLogForm([int]$n, [string]$one, [string]$few, [string]$many) {
    $m10 = $n % 10; $m100 = $n % 100
    if ($m10 -eq 1 -and $m100 -ne 11) { return $one }
    if ($m10 -ge 2 -and $m10 -le 4 -and ($m100 -lt 12 -or $m100 -gt 14)) { return $few }
    return $many
}
# tekst za pretragu: mala slova, bez kvacica (c = č = ć, dj = đ)
function ConvertTo-OLogSrch([string]$s) {
    if (-not $s) { return '' }
    $d = $s.ToLowerInvariant().Normalize([System.Text.NormalizationForm]::FormD)
    return [regex]::Replace($d, '\p{Mn}', '').Replace([string][char]0x0111, 'dj')
}
function Get-OLogTerms([string]$text) {
    $t = ConvertTo-OLogSrch $text
    $t = [regex]::Replace($t, "['\[\]%\*]", ' ')
    return @($t -split '\s+' | Where-Object { $_ })
}
# korisnik po Id-u: @{ Name; Login; Active; IsUser } (nepoznat Id -> "Korisnik #Id")
function Get-OLogUser([int]$id) {
    if ($id -lt 0) { return @{ Name = ''; Login = ''; Active = ''; IsUser = $false; Known = $false } }
    $u = $state.OLog.Users[$id]
    if ($null -ne $u) { return $u }
    return @{ Name = "Korisnik #$id"; Login = ''; Active = ''; IsUser = $false; Known = $false }
}
function Format-OLogPerson($r) {
    $n = Format-OLogName ((Get-OLogStr $r['Ime']) + ' ' + (Get-OLogStr $r['Prezime']))
    if (-not $n) { $n = Format-OLogName (Get-OLogStr $r['Subjekat']) }
    if (-not $n) { $n = Get-OLogStr $r['Login'] }
    if (-not $n) { $n = 'Korisnik #' + [string]$r['Id'] }
    return $n
}
function Get-OLogUserLabel($u) { return $u.Name + $(if ($u.Login) { ' (' + $u.Login + ')' } else { '' }) + $(if ($u.Active -eq 'F') { ' – neaktivan' } else { '' }) }

# ---------- korisnici (filter i imena u tabeli) ----------
function Update-OLogUsers($conn) {
    Invoke-OSql $conn $sqlLogUsers @{} 'table' 60
    $map = @{}; $byLabel = @{}
    $list = New-Object System.Collections.ArrayList
    foreach ($r in $state.ORes.Tables[0].Rows) {
        $id = [int]$r['Id']
        $u = @{ Name = (Format-OLogPerson $r); Login = (Get-OLogStr $r['Login']); Active = (Get-OLogStr $r['Aktivan']); IsUser = ([int]$r['JeKorisnik'] -eq 1); Known = $true; Id = $id }
        $map[$id] = $u
        if ($u.IsUser) { [void]$list.Add($u) }
    }
    $state.OLog.Users = $map
    $state.OLog.UsersKey = "$($conn.Server)|$($conn.Database)".ToUpperInvariant()
    $cur = $olUser.Text
    $tag = $olUser.Tag
    if ($tag -is [hashtable]) { $tag.Busy = $true }
    try {
        $olUser.Items.Filter = $null
        $olUser.Items.Clear()
        [void]$olUser.Items.Add($OLogAllUsers)
        foreach ($u in @($list | Sort-Object @{ Expression = { $_.Active -eq 'F' } }, @{ Expression = { $_.Name } })) {
            $lbl = Get-OLogUserLabel $u
            if ($byLabel.ContainsKey($lbl)) { $lbl += ' #' + $u.Id }
            $byLabel[$lbl] = $u.Id
            [void]$olUser.Items.Add($lbl)
        }
        $state.OLog.UserByLabel = $byLabel
        if ($cur -and $cur -ne $OLogAllUsers) { $olUser.Text = $cur } else { $olUser.SelectedIndex = 0 }
    } finally { if ($tag -is [hashtable]) { $tag.Busy = $false } }
}
# tekst iz polja Korisnik -> Id (izbor iz liste, prijava, ime i prezime ili broj); $null = nije pronadjen
function Find-OLogUserId([string]$text) {
    $t = $text.Trim()
    if (-not $t -or $t -eq $OLogAllUsers) { return $null }
    if ($state.OLog.UserByLabel.ContainsKey($t)) { return [int]$state.OLog.UserByLabel[$t] }
    $t2 = ($t -replace '\s*–\s*neaktivan$', '' -replace '\s*\([^)]*\)$', '').Trim()
    $hits = New-Object System.Collections.ArrayList
    foreach ($u in $state.OLog.Users.Values) {
        if (-not $u.IsUser) { continue }
        if ($u.Login -and $u.Login -eq $t) { return [int]$u.Id }
        if ($u.Name -eq $t2) { [void]$hits.Add($u.Id) }
    }
    if ($hits.Count -eq 1) { return [int]$hits[0] }
    if ($t -match '^#?(\d{1,9})$') { return [int]$Matches[1] }
    return $null
}

# ---------- opis baze (koje tabele i indeksi postoje) ----------
function Read-OLogMeta($ds) {
    $m = @{ T = @{}; Firma = ''; Sada = (Get-Date) }
    foreach ($r in $ds.Tables[0].Rows) {
        $n = [string]$r['Tabela']
        $m.T[$n] = @{ Name = $(if ($r['Ime'] -is [System.DBNull]) { $n } else { [string]$r['Ime'] }); On = ([int]$r['Postoji'] -eq 1)
                      Rows = [long]$r['Redova']; Pages = [long]$r['Stranica']; Lead = @{}; Idx = @{}; Cols = @{}; ColList = (New-Object System.Collections.ArrayList) }
    }
    foreach ($r in $ds.Tables[1].Rows) {
        $t = $m.T[[string]$r['Tabela']]
        if ($null -eq $t) { continue }
        $ix = [string]$r['Indeks']
        if (-not $t.Idx.ContainsKey($ix)) { $t.Idx[$ix] = New-Object System.Collections.ArrayList }
        [void]$t.Idx[$ix].Add([string]$r['Kolona'])
        if ([int]$r['Red'] -eq 1) { $t.Lead[[string]$r['Kolona']] = $true }
    }
    foreach ($r in $ds.Tables[2].Rows) {
        $t = $m.T[[string]$r['Tabela']]
        if ($null -ne $t) { $t.Cols[[string]$r['Kolona']] = [string]$r['Tip']; [void]$t.ColList.Add([string]$r['Kolona']) }
    }
    if ($ds.Tables.Count -gt 3 -and $ds.Tables[3].Rows.Count -gt 0) {
        $x = $ds.Tables[3].Rows[0]
        $m.Firma = Get-OLogStr $x['Firma']
        if ($x['Sada'] -isnot [System.DBNull]) { $m.Sada = [datetime]$x['Sada'] }
    }
    return $m
}
function Test-OLogTab($m, [string]$t, [string[]]$cols) {
    $x = $m.T[$t]
    if ($null -eq $x -or -not $x.On) { return $false }
    foreach ($c in $cols) { if (-not $x.Cols.ContainsKey($c)) { return $false } }
    return $true
}
function Test-OLogLead($m, [string]$t, [string]$col) { $x = $m.T[$t]; return ($null -ne $x -and $x.On -and $x.Lead.ContainsKey($col)) }
function Get-OLogTab($m, [string]$t) { return 'dbo.[' + ([string]$m.T[$t].Name).Replace(']', ']]') + ']' }
# mala tabela (cita se po periodu)
function Test-OLogSmall($m, [string]$t) { $x = $m.T[$t]; return ($null -ne $x -and $x.On -and $x.Pages -le $OLogSmallPages) }
# kako se cita velika istorija: 'time' (indeks po _dl_LastCh), 'key' (acKey), 'qid' (anQId), 'move' (anMoveQId); '' = nikako
function Get-OLogUndoMode($m, [string]$t, [string[]]$order) {
    if (-not (Test-OLogTab $m $t @('_dl_LastCh', '_dl_TypeCh', '_dl_UserCh'))) { return '' }
    foreach ($o in $order) {
        $col = switch ($o) { 'time' { '_dl_LastCh' } 'key' { 'acKey' } 'qid' { 'anQId' } 'move' { 'anMoveQId' } default { '' } }
        if ($col -and (Test-OLogLead $m $t $col) -and (Test-OLogTab $m $t @($col))) { return $o }
    }
    return ''
}
# veza stavke sa dokumentom za upite po #d: preko anMoveQId ako ima indeks, inace acKey
function Get-OLogItemLink($m, [string]$t, [string]$alias, [string]$qidCol) {
    if ((Test-OLogLead $m $t $qidCol) -and (Test-OLogTab $m $t @($qidCol))) { return "$alias.$qidCol = d.anQId" }
    return "$alias.acKey = d.acKey"
}
function Get-OLogMeta($conn) {
    $key = "$($conn.Server)|$($conn.Database)".ToUpperInvariant()
    if ($null -ne $state.OLog.Meta -and $state.OLog.MetaKey -eq $key) { return $state.OLog.Meta }
    Set-Msg $olStatus 'Provjeravam tabele logova u bazi (jednom dok je Cer IT otvoren)...' 'muted'
    Flush-UI $oWin
    Invoke-OSql $conn $sqlLogMeta @{} 'table' 60
    $m = Read-OLogMeta $state.ORes
    $state.OLog.Meta = $m; $state.OLog.MetaKey = $key
    Update-OLogSrcInfo $m
    return $m
}
# kratko pod naslovom: sta se moze vidjeti (i sta ne, ako nema indeksa)
function Get-OLogSrcText($m) {
    $have = New-Object System.Collections.ArrayList
    $miss = New-Object System.Collections.ArrayList
    if (Test-OLogTab $m 'tPA_SysLog' @('adTime')) { [void]$have.Add('prijave') }
    if (Test-OLogTab $m 'tPA_sysLogEvents' @('adTime')) { [void]$have.Add('otvaranja') }
    if (Test-OLogTab $m 'tPA_ReportLog' @('adTime')) { [void]$have.Add('ispisi') }
    [void]$have.Add('novi zapisi')
    $mh = Get-OLogUndoMode $m 'tHE_Move_UNDO' @('time', 'key', 'qid')
    $mi = Get-OLogUndoMode $m 'tHE_MoveItem_Undo' @('time', 'key', 'move', 'qid')
    if ($mh) { [void]$have.Add('istorija izmjena dokumenata') } elseif (Test-OLogTab $m 'tHE_Move_UNDO' @()) { [void]$miss.Add('istorija zaglavlja dokumenata (nema indeksa po vremenu ni ključu)') }
    if ($mi) { [void]$have.Add('stavki') } elseif (Test-OLogTab $m 'tHE_MoveItem_Undo' @()) { [void]$miss.Add('istorija stavki dokumenata (nema indeksa po vremenu ni ključu)') }
    if (Test-OLogTab $m 'tHE_SetSubj_Undo' @()) { [void]$have.Add('subjekata') }
    if (Test-OLogTab $m 'tPA_UserAutho_Undo' @()) { [void]$have.Add('prava korisnika') }
    [void]$have.Add('brisanja')
    $big = New-Object System.Collections.ArrayList
    foreach ($t in @('tPA_SetDocType_Undo', 'tPA_UserAutho_Undo', 'tHE_SetSubj_Undo', 'tHE_SetSubjContact_Undo', 'tHE_MoveCash_Undo', 'tHE_CashReg_Undo', 'tHE_CashRegItem_Undo')) {
        if ((Test-OLogTab $m $t @()) -and -not (Test-OLogSmall $m $t)) { [void]$big.Add($t) }
    }
    $s = 'Izvori: ' + ($have -join ', ') + '.'
    if ($big.Count -gt 0) { $s += '  Ne pretražuje se po periodu (tabela istorije je prevelika): ' + ($big -join ', ') + '.' }
    if ($miss.Count -gt 0) { $s += '  Ne može se čitati bez punog prolaza kroz tabelu: ' + ($miss -join '; ') + ' - vide se samo zadnje izmjene.' }
    return $s
}
function Update-OLogSrcInfo($m) {
    $olSrc.Text = Get-OLogSrcText $m
    Show-Visible $olSrc $true
}

# ---------- sastavljanje upita (samo izvori koji postoje; svaki u svom TRY / CATCH) ----------
$OLogHead = @'
SET NOCOUNT ON;
-- Cer IT - Operacije - Logovi (sastavljeno u aplikaciji prema tabelama i indeksima baze). Samo citanje.
-- Privremene tabele: tekst u kolaciji baze (ne tempdb), da poredjenje sa tabelama Pantheona ne javi sukob kolacija.
DECLARE @n int;
CREATE TABLE #e (Izvor varchar(16) COLLATE DATABASE_DEFAULT NOT NULL, Tip varchar(4) COLLATE DATABASE_DEFAULT NULL, Vrijeme datetime NOT NULL, KorisnikId int NULL, Racunar nvarchar(128) COLLATE DATABASE_DEFAULT NULL,
    Kljuc nvarchar(200) COLLATE DATABASE_DEFAULT NULL, QId int NULL, Br int NULL, Ident nvarchar(40) COLLATE DATABASE_DEFAULT NULL, Naziv nvarchar(300) COLLATE DATABASE_DEFAULT NULL, VrstaDok nvarchar(10) COLLATE DATABASE_DEFAULT NULL,
    T1 nvarchar(400) COLLATE DATABASE_DEFAULT NULL, T2 nvarchar(400) COLLATE DATABASE_DEFAULT NULL, T3 nvarchar(400) COLLATE DATABASE_DEFAULT NULL, Iznos float NULL, Cilj int NULL);
CREATE TABLE #m (Izvor varchar(60) COLLATE DATABASE_DEFAULT NOT NULL, Poruka nvarchar(2000) COLLATE DATABASE_DEFAULT NULL, Broj int NULL, Najvise int NULL);
CREATE TABLE #d (acKey char(13) COLLATE DATABASE_DEFAULT NOT NULL PRIMARY KEY, anQId int NULL, acDocType char(4) COLLATE DATABASE_DEFAULT NULL, acReceiver varchar(30) COLLATE DATABASE_DEFAULT NULL, acIssuer varchar(30) COLLATE DATABASE_DEFAULT NULL,
    anForPay float NULL, adTimeIns datetime NULL, anUserIns int NULL, adTimeChg datetime NULL, anUserChg int NULL, Obrisan bit NOT NULL DEFAULT 0, Flags int NULL);
CREATE TABLE #di (anQId int NOT NULL PRIMARY KEY);

'@
function Add-OLogPart($b, [string]$src, [string]$sql, [string]$max = '@max') {
    $t = $sql.Trim().TrimEnd(';')
    [void]$b.Sb.Append("BEGIN TRY`r`n").Append($t).Append(";`r`nSET @n = @@ROWCOUNT;`r`nINSERT INTO #m (Izvor, Broj, Najvise) VALUES ('").Append($src).Append("', @n, ").Append($max).Append(");`r`nEND TRY`r`nBEGIN CATCH`r`n    INSERT INTO #m (Izvor, Poruka) VALUES ('").Append($src).Append("', ERROR_MESSAGE());`r`nEND CATCH`r`n`r`n")
    [void]$b.Parts.Add($src)
}
function Add-OLogSkip($b, [string]$what) { if ($b.Skip -notcontains $what) { [void]$b.Skip.Add($what) } }
# uslovi: period (samo ako je zadat), korisnik
function Get-OLogTc([string]$col, $f) {
    $s = ''
    if ($null -ne $f.Od) { $s += " AND $col >= @od" }
    if ($null -ne $f.Do) { $s += " AND $col < @do" }
    return $s
}
function Get-OLogUc([string]$col, $f) { if ($null -ne $f.Kor) { return " AND $col = @kor" }; return '' }

function New-OLogQuery($m, $f) {
    $b = @{ Sb = (New-Object System.Text.StringBuilder); Parts = (New-Object System.Collections.ArrayList); Skip = (New-Object System.Collections.ArrayList) }
    [void]$b.Sb.Append($OLogHead)
    $hasDoc = [bool]$f.Key; $hasId = [bool]$f.Ident; $hasUser = ($null -ne $f.Kor); $narrow = ($hasDoc -or $hasId)
    $tMove = 'tHE_Move'; $tItem = 'tHE_MoveItem'
    $moveOk = Test-OLogTab $m $tMove @('acKey', 'anQId', 'acDocType', 'acReceiver', 'acIssuer', 'anForPay', 'adTimeIns', 'anUserIns', 'adTimeChg', 'anUserChg')
    $itemOk = Test-OLogTab $m $tItem @('acKey', 'anQId', 'anNo', 'acIdent', 'acName', 'anQty', 'adTimeIns', 'anUserIns', 'adTimeChg', 'anUserChg')
    $modeH = $(if ($hasDoc) { Get-OLogUndoMode $m 'tHE_Move_UNDO' @('key', 'qid', 'time') } else { Get-OLogUndoMode $m 'tHE_Move_UNDO' @('time', 'key', 'qid') })
    $modeI = $(if ($hasDoc) { Get-OLogUndoMode $m 'tHE_MoveItem_Undo' @('key', 'move', 'qid', 'time') } else { Get-OLogUndoMode $m 'tHE_MoveItem_Undo' @('time', 'key', 'move', 'qid') })
    if ($modeH -and -not (Test-OLogTab $m 'tHE_Move_UNDO' @('acKey', 'anQId', 'acDocType', 'acReceiver', 'acIssuer', 'anForPay'))) { $modeH = '' }
    if ($modeI -and -not (Test-OLogTab $m 'tHE_MoveItem_Undo' @('acKey', 'anQId', 'anNo', 'acIdent', 'acName', 'anQty'))) { $modeI = '' }
    if ($modeI -eq 'qid' -and -not $itemOk) { $modeI = '' }
    $undoAny = [bool]($modeH -or $modeI)
    $mv = Get-OLogTab $m $tMove
    $dIns = 'INSERT INTO #d (acKey, anQId, acDocType, acReceiver, acIssuer, anForPay, adTimeIns, anUserIns, adTimeChg, anUserChg)'
    $dSel = 'm.acKey, m.anQId, m.acDocType, m.acReceiver, m.acIssuer, m.anForPay, m.adTimeIns, m.anUserIns, m.adTimeChg, m.anUserChg'
    $chgOrd = $(if (Test-OLogLead $m $tMove 'adTimeChg') { 'm.adTimeChg' } else { 'ISNULL(m.adTimeChg, m.adTimeIns)' })
    $chgFrom = $(if ($null -eq $f.Od) { '' } elseif (Test-OLogLead $m $tMove 'adTimeChg') { ' AND m.adTimeChg >= @od' } else { ' AND (m.adTimeChg >= @od OR (m.adTimeChg IS NULL AND m.adTimeIns >= @od))' })

    # --- dokumenti (tHE_Move) cija se istorija gleda: #d ---
    if ($moveOk) {
        if ($hasDoc) {
            Add-OLogPart $b 'DOCS' "$dIns SELECT $dSel FROM $mv m WITH (NOLOCK) WHERE m.acKey = @key" '1'
        } elseif ($hasId) {
            if ($itemOk) {
                $lk = (Get-OLogItemLink $m $tItem 'mi' 'anMoveQId').Replace('d.anQId', 'm.anQId').Replace('d.acKey', 'm.acKey')
                Add-OLogPart $b 'DOCS' ("$dIns SELECT TOP (@maxDocs) $dSel FROM $mv m WITH (NOLOCK) WHERE EXISTS (SELECT 1 FROM " + (Get-OLogTab $m $tItem) +
                    " mi WITH (NOLOCK) WHERE $lk AND mi.acIdent = @ident)$chgFrom ORDER BY $chgOrd DESC") '@maxDocs'
            }
        } else {
            if (-not $hasUser -or $undoAny) {
                Add-OLogPart $b 'DOCS' "$dIns SELECT TOP (@maxDocs) $dSel FROM $mv m WITH (NOLOCK) WHERE 1 = 1$chgFrom ORDER BY $chgOrd DESC" '@maxDocs'
            }
            if ($hasUser) {
                Add-OLogPart $b 'DOCS_USER' ("$dIns SELECT TOP (@maxDocs) $dSel FROM $mv m WITH (NOLOCK) WHERE (m.anUserIns = @kor OR m.anUserChg = @kor)$chgFrom" +
                    " AND NOT EXISTS (SELECT 1 FROM #d x WHERE x.acKey = m.acKey) ORDER BY $chgOrd DESC") '@maxDocs'
            }
        }
        # obrisani dokumenti (kljuc i vrijeme brisanja; ko - iz istorije zaglavlja)
        if (-not $hasId -and ($modeH -or $modeI) -and (Test-OLogTab $m 'tPA_PrimaryKeyStringDeletes' @('acTableName', 'acPrimaryKey', 'anQId', 'adCreated'))) {
            $pk = Get-OLogTab $m 'tPA_PrimaryKeyStringDeletes'
            $c = $(if ($hasDoc) { ' AND p.acPrimaryKey = @key' } else { Get-OLogTc 'p.adCreated' $f })
            Add-OLogPart $b 'DOCS_DEL' ("INSERT INTO #d (acKey, anQId, Obrisan) SELECT TOP (@maxDocs) LEFT(p.acPrimaryKey, 13), MAX(p.anQId), 1 FROM $pk p WITH (NOLOCK)" +
                " WHERE p.acTableName = 'tHE_Move' AND LEN(p.acPrimaryKey) = 13$c AND NOT EXISTS (SELECT 1 FROM #d x WHERE x.acKey = LEFT(p.acPrimaryKey, 13))" +
                " GROUP BY LEFT(p.acPrimaryKey, 13) ORDER BY MAX(p.adCreated) DESC") '@maxDocs'
        }
        if (Test-OLogTab $m 'tHE_SetSubj' @('acSubject', 'acWarehouse')) {
            $sj = Get-OLogTab $m 'tHE_SetSubj'
            Add-OLogPart $b 'DOCS_FLAGS' ("UPDATE #d SET Flags = (CASE WHEN #d.acReceiver = @firma OR r.acWarehouse = 'T' THEN 1 ELSE 0 END) + (CASE WHEN #d.acIssuer = @firma OR i.acWarehouse = 'T' THEN 2 ELSE 0 END)" +
                " FROM #d LEFT JOIN $sj r WITH (NOLOCK) ON r.acSubject = #d.acReceiver LEFT JOIN $sj i WITH (NOLOCK) ON i.acSubject = #d.acIssuer") '0'
        }
    } else { Add-OLogSkip $b 'dokumenti (tHE_Move)' }

    # --- jedan dokument: otvaranja i ispisi se traze od kreiranja (ne kroz cijeli dnevnik) ---
    if ($hasDoc) {
        $ord = $(if (Test-OLogTab $m 'tHE_Order' @('acKey', 'adTimeIns')) { ' UNION ALL SELECT o.adTimeIns FROM ' + (Get-OLogTab $m 'tHE_Order') + ' o WITH (NOLOCK) WHERE o.acKey = @key' } else { '' })
        [void]$b.Sb.Append(@"
DECLARE @dStart datetime;
BEGIN TRY
    SELECT @dStart = MIN(x.t) FROM (SELECT d.adTimeIns AS t FROM #d d$ord) x;
    IF @dStart IS NOT NULL
    BEGIN
        SET @dStart = DATEADD(DAY, -1, @dStart);
        IF @odEv IS NULL OR @odEv < @dStart SET @odEv = @dStart;
        IF @doEv IS NULL OR @doEv > DATEADD(DAY, $($OLogEvDays + 1), @dStart) SET @doEv = DATEADD(DAY, $($OLogEvDays + 1), @dStart);
        IF @odRp IS NULL OR @odRp < @dStart SET @odRp = @dStart;
        IF @doRp IS NULL OR @doRp > DATEADD(DAY, $($OLogRpDays + 1), @dStart) SET @doRp = DATEADD(DAY, $($OLogRpDays + 1), @dStart);
    END
END TRY
BEGIN CATCH
    INSERT INTO #m (Izvor, Poruka) VALUES ('DOC_RANGE', ERROR_MESSAGE());
END CATCH


"@)
    }

    # --- prijave / odjave ---
    if (-not $narrow) {
        if (Test-OLogTab $m 'tPA_SysLog' @('adTime', 'anUserId', 'acType', 'acHostName', 'acSetOf')) {
            Add-OLogPart $b 'SYSLOG' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Racunar, T1) SELECT TOP (@max) 'SYSLOG', LEFT(LTRIM(RTRIM(l.acType)), 4), l.adTime, l.anUserId, l.acHostName," +
                " LEFT(ISNULL(l.acSetOf, N''), 100) FROM " + (Get-OLogTab $m 'tPA_SysLog') + " l WITH (NOLOCK) WHERE l.adTime IS NOT NULL" + (Get-OLogTc 'l.adTime' $f) + (Get-OLogUc 'l.anUserId' $f) +
                " ORDER BY l.adTime DESC")
        } else { Add-OLogSkip $b 'prijave (tPA_SysLog)' }
    }
    # --- otvaranja (Dnevnik dogadjaja) ---
    if (Test-OLogTab $m 'tPA_sysLogEvents' @('adTime', 'anUserId', 'acType', 'acHostName', 'acCaption', 'acClassName', 'acNavigatorValue', 'acTreeListSelValue', 'acDocType')) {
        $ev = Get-OLogTab $m 'tPA_sysLogEvents'
        $jn = ''; $nm = 'NULL'
        if (Test-OLogTab $m 'tHE_SetItem' @('acIdent', 'acName')) { $jn = ' LEFT JOIN ' + (Get-OLogTab $m 'tHE_SetItem') + " si WITH (NOLOCK) ON e.acClassName LIKE 'TSifMS%' AND si.acIdent = LEFT(e.acNavigatorValue, 16) COLLATE DATABASE_DEFAULT"; $nm = 'si.acName' }
        $c = ' AND e.adTime >= ISNULL(@odEv, ''19000101'') AND e.adTime < ISNULL(@doEv, ''99991231'')' + (Get-OLogUc 'e.anUserId' $f)
        if ($hasDoc) { $c += ' AND (e.acNavigatorValue = @view OR e.acCaption LIKE @viewLike)' }
        if ($hasId) { $c += " AND e.acNavigatorValue = @ident AND e.acClassName LIKE 'TSifMS%'" }
        Add-OLogPart $b 'EVENT' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Racunar, T1, T2, T3, VrstaDok, Kljuc, Naziv) SELECT TOP (@max) 'EVENT', LEFT(LTRIM(RTRIM(e.acType)), 4)," +
            " e.adTime, e.anUserId, e.acHostName, LEFT(e.acCaption, 400), LEFT(e.acClassName, 127), LEFT(e.acTreeListSelValue, 255), e.acDocType, LEFT(e.acNavigatorValue, 200), $nm" +
            " FROM $ev e WITH (NOLOCK)$jn WHERE e.adTime IS NOT NULL$c ORDER BY e.adTime DESC")
    } else { Add-OLogSkip $b 'otvaranja (tPA_sysLogEvents)' }
    # --- ispisi ---
    if (-not $hasId) {
        if (Test-OLogTab $m 'tPA_ReportLog' @('adTime', 'anUserId', 'acReport', 'acParameters', 'acType', 'acHostName')) {
            $rl = Get-OLogTab $m 'tPA_ReportLog'
            $jn = ''; $nm = 'NULL'
            if (Test-OLogTab $m 'tPA_Reports' @('acReport', 'acName')) { $jn = ' LEFT JOIN ' + (Get-OLogTab $m 'tPA_Reports') + ' rp WITH (NOLOCK) ON rp.acReport = r.acReport'; $nm = 'rp.acName' }
            $ob = $(if (Test-OLogTab $m 'tPA_ReportLog' @('acObjectName')) { 'LEFT(r.acObjectName, 50)' } else { 'NULL' })
            $c = ' AND r.adTime >= ISNULL(@odRp, ''19000101'') AND r.adTime < ISNULL(@doRp, ''99991231'')' + (Get-OLogUc 'r.anUserId' $f)
            if ($hasDoc) { $c += ' AND r.acParameters = @key' }
            Add-OLogPart $b 'REPORT' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Racunar, T1, T2, Kljuc, T3) SELECT TOP (@max) 'REPORT', LEFT(LTRIM(RTRIM(r.acType)), 4), r.adTime, r.anUserId," +
                " r.acHostName, r.acReport, $nm, LEFT(r.acParameters, 100), $ob FROM $rl r WITH (NOLOCK)$jn WHERE r.adTime IS NOT NULL$c ORDER BY r.adTime DESC")
        } else { Add-OLogSkip $b 'ispisi (tPA_ReportLog)' }
    }

    # --- dokumenti: novi, zadnja izmjena (bez istorije), istorija zaglavlja i stavki, dodane stavke ---
    if ($moveOk) {
        Add-OLogPart $b 'MOVE_INS' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId) SELECT TOP (@max) 'MOVE_INS', 'N', d.adTimeIns, d.anUserIns, d.acKey, d.anQId FROM #d d" +
            " WHERE d.Obrisan = 0 AND d.adTimeIns IS NOT NULL" + (Get-OLogTc 'd.adTimeIns' $f) + (Get-OLogUc 'd.anUserIns' $f) + ' ORDER BY d.adTimeIns DESC')
        if (-not $hasId) {
            Add-OLogPart $b 'MOVE_LAST' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId) SELECT TOP (@max) 'MOVE_LAST', 'U', d.adTimeChg, d.anUserChg, d.acKey, d.anQId FROM #d d" +
                " WHERE d.Obrisan = 0 AND d.adTimeChg > DATEADD(SECOND, 2, ISNULL(d.adTimeIns, '19000101'))" + (Get-OLogTc 'd.adTimeChg' $f) + (Get-OLogUc 'd.anUserChg' $f) + ' ORDER BY d.adTimeChg DESC')
        }
        # istorija zaglavlja (ne uz ident: tu su bitne stavke)
        if (-not $hasId) {
            if ($modeH) {
                $uh = Get-OLogTab $m 'tHE_Move_UNDO'
                $sel = "INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, VrstaDok, T1, T2, Iznos) SELECT TOP (@max) 'MOVE_UNDO', LEFT(u._dl_TypeCh, 1), u._dl_LastCh, u._dl_UserCh, u.acKey, u.anQId, u.acDocType, u.acReceiver, u.acIssuer, u.anForPay"
                $c = (Get-OLogTc 'u._dl_LastCh' $f) + (Get-OLogUc 'u._dl_UserCh' $f)
                switch ($modeH) {
                    'time' {
                        $x = $(if ($hasDoc) { ' AND u.acKey = @key AND u._dl_LastCh >= ISNULL(@dStart, DATEADD(DAY, -400, GETDATE()))' } else { '' })
                        Add-OLogPart $b 'MOVE_UNDO' "$sel FROM $uh u WITH (NOLOCK) WHERE u._dl_LastCh IS NOT NULL$c$x ORDER BY u._dl_LastCh DESC"
                    }
                    'key' { Add-OLogPart $b 'MOVE_UNDO' "$sel FROM #d d INNER JOIN $uh u WITH (NOLOCK) ON u.acKey = d.acKey WHERE u._dl_LastCh IS NOT NULL$c ORDER BY u._dl_LastCh DESC OPTION (LOOP JOIN)" }
                    'qid' { Add-OLogPart $b 'MOVE_UNDO' "$sel FROM #d d INNER JOIN $uh u WITH (NOLOCK) ON u.anQId = d.anQId WHERE u._dl_LastCh IS NOT NULL$c ORDER BY u._dl_LastCh DESC OPTION (LOOP JOIN)" }
                }
            }
        }
        # istorija stavki
        if ($modeI) {
            $ui = Get-OLogTab $m 'tHE_MoveItem_Undo'
            $sel = "INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, Br, Ident, Naziv, Iznos) SELECT TOP (@max * 2) 'MOVEITEM_UNDO', LEFT(u._dl_TypeCh, 1), u._dl_LastCh, u._dl_UserCh, u.acKey, u.anQId, u.anNo, u.acIdent, u.acName, u.anQty"
            $c = (Get-OLogTc 'u._dl_LastCh' $f) + (Get-OLogUc 'u._dl_UserCh' $f) + $(if ($hasId) { ' AND u.acIdent = @ident' } else { '' })
            switch ($modeI) {
                'time' {
                    $x = $(if ($hasDoc) { ' AND u.acKey = @key AND u._dl_LastCh >= ISNULL(@dStart, DATEADD(DAY, -400, GETDATE()))' } else { '' })
                    Add-OLogPart $b 'MOVEITEM_UNDO' "$sel FROM $ui u WITH (NOLOCK) WHERE u._dl_LastCh IS NOT NULL$c$x ORDER BY u._dl_LastCh DESC" '@max * 2'
                }
                'key'  { Add-OLogPart $b 'MOVEITEM_UNDO' "$sel FROM #d d INNER JOIN $ui u WITH (NOLOCK) ON u.acKey = d.acKey WHERE u._dl_LastCh IS NOT NULL$c ORDER BY u._dl_LastCh DESC OPTION (LOOP JOIN)" '@max * 2' }
                'move' { Add-OLogPart $b 'MOVEITEM_UNDO' "$sel FROM #d d INNER JOIN $ui u WITH (NOLOCK) ON u.anMoveQId = d.anQId WHERE u._dl_LastCh IS NOT NULL$c ORDER BY u._dl_LastCh DESC OPTION (LOOP JOIN)" '@max * 2' }
                'qid' {
                    $lk = Get-OLogItemLink $m $tItem 'i' 'anMoveQId'
                    Add-OLogPart $b 'ITEMS_QID' ("INSERT INTO #di (anQId) SELECT DISTINCT i.anQId FROM #d d INNER JOIN " + (Get-OLogTab $m $tItem) + " i WITH (NOLOCK) ON $lk" +
                        " WHERE i.anQId IS NOT NULL" + $(if ($hasId) { ' AND i.acIdent = @ident' } else { '' }) + ' OPTION (LOOP JOIN)') '0'
                    if (Test-OLogTab $m 'tPA_PrimaryKeyStringIntDeletes' @('acTableName', 'acStringKey1', 'anQId')) {
                        Add-OLogPart $b 'ITEMS_QID_DEL' ("INSERT INTO #di (anQId) SELECT DISTINCT p.anQId FROM " + (Get-OLogTab $m 'tPA_PrimaryKeyStringIntDeletes') +
                            " p WITH (NOLOCK) INNER JOIN #d d ON d.acKey = LEFT(p.acStringKey1, 13) WHERE p.acTableName = 'tHE_MoveItem' AND p.anQId IS NOT NULL" +
                            " AND NOT EXISTS (SELECT 1 FROM #di z WHERE z.anQId = p.anQId)") '0'
                    }
                    Add-OLogPart $b 'MOVEITEM_UNDO' "$sel FROM #di x INNER JOIN $ui u WITH (NOLOCK) ON u.anQId = x.anQId WHERE u._dl_LastCh IS NOT NULL$c ORDER BY u._dl_LastCh DESC OPTION (LOOP JOIN)" '@max * 2'
                }
            }
        }
        if ($itemOk) {
            $lk = Get-OLogItemLink $m $tItem 'i' 'anMoveQId'
            $it = Get-OLogTab $m $tItem
            $idc = $(if ($hasId) { ' AND i.acIdent = @ident' } else { '' })
            Add-OLogPart $b 'MOVEITEM_ADD' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, Br, Ident, Naziv, Iznos) SELECT TOP (@max * 2) 'MOVEITEM_ADD', 'N', i.adTimeIns, i.anUserIns, d.acKey, i.anQId, i.anNo, i.acIdent, i.acName, i.anQty" +
                " FROM #d d INNER JOIN $it i WITH (NOLOCK) ON $lk WHERE d.Obrisan = 0 AND i.adTimeIns IS NOT NULL" + (Get-OLogTc 'i.adTimeIns' $f) + (Get-OLogUc 'i.anUserIns' $f) + $idc +
                ' ORDER BY i.adTimeIns DESC OPTION (LOOP JOIN)') '@max * 2'
            if (-not $modeI) {
                Add-OLogPart $b 'MOVEITEM_LAST' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, Br, Ident, Naziv, Iznos) SELECT TOP (@max) 'MOVEITEM_LAST', 'U', i.adTimeChg, i.anUserChg, d.acKey, i.anQId, i.anNo, i.acIdent, i.acName, i.anQty" +
                    " FROM #d d INNER JOIN $it i WITH (NOLOCK) ON $lk WHERE d.Obrisan = 0 AND i.adTimeChg > DATEADD(SECOND, 2, ISNULL(i.adTimeIns, '19000101'))" + (Get-OLogTc 'i.adTimeChg' $f) + (Get-OLogUc 'i.anUserChg' $f) + $idc +
                    ' ORDER BY i.adTimeChg DESC OPTION (LOOP JOIN)')
            }
        }
    }
    # placanja na dokumentu (male tabele istorije)
    if (-not $hasId) {
        foreach ($p in @(@{ S = 'MOVECASH_UNDO'; T = 'tHE_MoveCash_Undo'; Br = 'anNo'; T1 = 'acPayMethod'; A = 'anAmount' }, @{ S = 'INSTPAY_UNDO'; T = 'tHE_MoveInstPay_Undo'; Br = 'anInstalment'; T1 = 'acPayMethod'; A = 'anAmount' })) {
            if ((Test-OLogTab $m $p.T @('_dl_LastCh', '_dl_TypeCh', '_dl_UserCh', 'acKey', $p.Br, $p.T1, $p.A)) -and (Test-OLogSmall $m $p.T)) {
                Add-OLogPart $b $p.S ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, Br, T1, Iznos) SELECT TOP (@max) '" + $p.S + "', LEFT(u._dl_TypeCh, 1), u._dl_LastCh, u._dl_UserCh, u.acKey, u." + $p.Br +
                    ', u.' + $p.T1 + ', u.' + $p.A + ' FROM ' + (Get-OLogTab $m $p.T) + ' u WITH (NOLOCK) WHERE u._dl_LastCh IS NOT NULL' + (Get-OLogTc 'u._dl_LastCh' $f) + (Get-OLogUc 'u._dl_UserCh' $f) +
                    $(if ($hasDoc) { ' AND u.acKey = @key' } else { '' }) + ' ORDER BY u._dl_LastCh DESC')
            }
        }
    }
    # --- narudzbenice (tHE_Order nema istoriju: novi i zadnja izmjena) ---
    if (Test-OLogTab $m 'tHE_Order' @('acKey', 'anQId', 'acDocType', 'acReceiver', 'anForPay', 'adTimeIns', 'anUserIns', 'adTimeChg', 'anUserChg')) {
        $ot = Get-OLogTab $m 'tHE_Order'
        $c = $(if ($hasDoc) { ' AND o.acKey = @key' } else { '' })
        if ($hasId) {
            if (Test-OLogTab $m 'tHE_OrderItem' @('acKey', 'acIdent')) {
                $lk = $(if ((Test-OLogLead $m 'tHE_OrderItem' 'anOrderQId') -and (Test-OLogTab $m 'tHE_OrderItem' @('anOrderQId'))) { 'oi.anOrderQId = o.anQId' } else { 'oi.acKey = o.acKey' })
                $c += ' AND EXISTS (SELECT 1 FROM ' + (Get-OLogTab $m 'tHE_OrderItem') + " oi WITH (NOLOCK) WHERE $lk AND oi.acIdent = @ident)"
            } else { $c = $null }
        }
        if ($null -ne $c) {
            $cons = $(if (Test-OLogTab $m 'tHE_Order' @('acConsignee')) { 'o.acConsignee' } else { 'NULL' })
            Add-OLogPart $b 'ORDER_INS' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, VrstaDok, T1, T2, Iznos) SELECT TOP (@max) 'ORDER_INS', 'N', o.adTimeIns, o.anUserIns, o.acKey, o.anQId, o.acDocType, o.acReceiver, $cons, o.anForPay" +
                " FROM $ot o WITH (NOLOCK) WHERE o.adTimeIns IS NOT NULL" + (Get-OLogTc 'o.adTimeIns' $f) + (Get-OLogUc 'o.anUserIns' $f) + "$c ORDER BY o.adTimeIns DESC")
            Add-OLogPart $b 'ORDER_LAST' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, VrstaDok, T1, T2, Iznos) SELECT TOP (@max) 'ORDER_LAST', 'U', o.adTimeChg, o.anUserChg, o.acKey, o.anQId, o.acDocType, o.acReceiver, $cons, o.anForPay" +
                " FROM $ot o WITH (NOLOCK) WHERE o.adTimeChg > DATEADD(SECOND, 2, ISNULL(o.adTimeIns, '19000101'))" + (Get-OLogTc 'o.adTimeChg' $f) + (Get-OLogUc 'o.anUserChg' $f) + "$c ORDER BY o.adTimeChg DESC")
        }
    }
    # --- artikli (tHE_SetItem nema istoriju: novi i zadnja izmjena) ---
    if (-not $hasDoc -and (Test-OLogTab $m 'tHE_SetItem' @('acIdent', 'acName', 'anQId', 'adTimeIns', 'anUserIns', 'adTimeChg', 'anUserChg'))) {
        $st = Get-OLogTab $m 'tHE_SetItem'
        $c = $(if ($hasId) { ' AND s.acIdent = @ident' } else { '' })
        Add-OLogPart $b 'ART_INS' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, Ident, Naziv) SELECT TOP (@max) 'ART_INS', 'N', s.adTimeIns, s.anUserIns, s.acIdent, s.anQId, s.acIdent, s.acName" +
            " FROM $st s WITH (NOLOCK) WHERE s.adTimeIns IS NOT NULL" + (Get-OLogTc 's.adTimeIns' $f) + (Get-OLogUc 's.anUserIns' $f) + "$c ORDER BY s.adTimeIns DESC")
        Add-OLogPart $b 'ART_LAST' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, Ident, Naziv) SELECT TOP (@max) 'ART_LAST', 'U', s.adTimeChg, s.anUserChg, s.acIdent, s.anQId, s.acIdent, s.acName" +
            " FROM $st s WITH (NOLOCK) WHERE s.adTimeChg > DATEADD(SECOND, 2, ISNULL(s.adTimeIns, '19000101'))" + (Get-OLogTc 's.adTimeChg' $f) + (Get-OLogUc 's.anUserChg' $f) + "$c ORDER BY s.adTimeChg DESC")
    }
    # cijene artikla po objektima (samo uz ident: tabela je velika, ali indeks pocinje identom)
    if ($hasId -and (Test-OLogTab $m 'tHE_SetItemPriceForWrh' @('acIdent', 'acWarehouse', 'anRTPrice', 'anQId', 'adTimeChg', 'anUserChg', 'adTimeIns'))) {
        Add-OLogPart $b 'PRICE_LAST' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, Ident, T1, Iznos) SELECT TOP (@max) 'PRICE_LAST', 'U', p.adTimeChg, p.anUserChg, p.acIdent, p.anQId, p.acIdent, p.acWarehouse, p.anRTPrice" +
            ' FROM ' + (Get-OLogTab $m 'tHE_SetItemPriceForWrh') + " p WITH (NOLOCK) WHERE p.acIdent = @ident AND p.adTimeChg > DATEADD(SECOND, 2, ISNULL(p.adTimeIns, '19000101'))" +
            (Get-OLogTc 'p.adTimeChg' $f) + (Get-OLogUc 'p.anUserChg' $f) + ' ORDER BY p.adTimeChg DESC')
    }
    # --- subjekti, kontakti / korisnici, prava, vrste dokumenata, parametri, blagajna, nalozi (bez dokumenta i identa) ---
    if (-not $narrow) {
        if (Test-OLogTab $m 'tHE_SetSubj' @('acSubject', 'acName2', 'anQId', 'adTimeIns', 'anUserIns')) {
            Add-OLogPart $b 'SUBJ_INS' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, Naziv) SELECT TOP (@max) 'SUBJ_INS', 'N', s.adTimeIns, s.anUserIns, s.acSubject, s.anQId, LEFT(s.acName2, 300)" +
                ' FROM ' + (Get-OLogTab $m 'tHE_SetSubj') + ' s WITH (NOLOCK) WHERE s.adTimeIns IS NOT NULL' + (Get-OLogTc 's.adTimeIns' $f) + (Get-OLogUc 's.anUserIns' $f) + ' ORDER BY s.adTimeIns DESC')
        }
        $smalls = @(
            @{ S = 'SUBJ_UNDO'; T = 'tHE_SetSubj_Undo'; Need = @('acSubject', 'acName2', 'anQId'); Cols = 'Kljuc, QId, Naziv'; Sel = 'u.acSubject, u.anQId, LEFT(u.acName2, 300)' },
            @{ S = 'CONTACT_UNDO'; T = 'tHE_SetSubjContact_Undo'; Need = @('acSubject', 'anUserID', 'acName', 'acSurname', 'acUserId', 'anQId'); Cols = 'Kljuc, QId, Cilj, T1, Naziv'
               Sel = "u.acUserId, u.anQId, u.anUserID, u.acSubject, LEFT(LTRIM(RTRIM(ISNULL(u.acName, N'') + N' ' + ISNULL(u.acSurname, N''))), 300)" },
            @{ S = 'AUTHO_UNDO'; T = 'tPA_UserAutho_Undo'; Need = @('anUserId', 'acFunction'); Cols = 'Cilj, Kljuc, T1, Naziv'; Sel = 'u.anUserId, u.acFunction, @@PERMIT@@, @@FNAME@@'; Join = 'FUNC' },
            @{ S = 'AUTHOFUNC_UNDO'; T = 'tPA_SetAuthoFunc_Undo'; Need = @('acFunction', 'acName'); Cols = 'Kljuc, Naziv'; Sel = 'u.acFunction, LEFT(u.acName, 300)' },
            @{ S = 'GROUPPROF_UNDO'; T = 'tPA_UserGroupProfile_Undo'; Need = @('anUserGroup', 'acChild'); Cols = 'Cilj, Kljuc, Naziv'; Sel = 'u.anUserGroup, u.acChild, @@GNAME@@'; Join = 'GROUP' },
            @{ S = 'DOCTYPE_UNDO'; T = 'tPA_SetDocType_Undo'; Need = @('acDocType', 'acName'); Cols = 'Kljuc, VrstaDok, Naziv'; Sel = 'u.acDocType, u.acDocType, LEFT(u.acName, 300)' },
            @{ S = 'CASH_UNDO'; T = 'tHE_CashReg_Undo'; Need = @('acKey', 'anQId', 'acDocType', 'acSubject', 'anValue'); Cols = 'Kljuc, QId, VrstaDok, T1, Iznos'; Sel = 'u.acKey, u.anQId, u.acDocType, u.acSubject, u.anValue' },
            @{ S = 'CASHITEM_UNDO'; T = 'tHE_CashRegItem_Undo'; Need = @('acKey', 'anNo', 'acName', 'anAmount'); Cols = 'Kljuc, Br, Naziv, Iznos'; Sel = 'u.acKey, u.anNo, LEFT(u.acName, 300), u.anAmount' }
        )
        foreach ($p in @('tPA_SysParam', 'tPA_SysParamSys', 'tHE_SetParam', 'tDE_SetParam')) {
            $smalls += @{ S = 'PARAM_UNDO'; M = "PARAM_UNDO $p"; T = ($p + '_Undo'); Need = @(); Cols = 'T1'; Sel = "'" + $p + "'" }
        }
        foreach ($p in $smalls) {
            if (-not (Test-OLogTab $m $p.T (@('_dl_LastCh', '_dl_TypeCh', '_dl_UserCh') + $p.Need))) { continue }
            if (-not (Test-OLogSmall $m $p.T)) { continue }                     # prevelika za citanje po periodu (pise ispod naslova)
            $sel = $p.Sel; $jn = ''
            if ($p.Join -eq 'FUNC') {
                $perm = $(if (Test-OLogTab $m $p.T @('acPermit')) { 'u.acPermit' } else { 'NULL' })
                $sel = $sel.Replace('@@PERMIT@@', $perm)
                if (Test-OLogTab $m 'tPA_SetAuthoFunc' @('acFunction', 'acName')) { $jn = ' LEFT JOIN ' + (Get-OLogTab $m 'tPA_SetAuthoFunc') + ' fn WITH (NOLOCK) ON fn.acFunction = u.acFunction'; $sel = $sel.Replace('@@FNAME@@', 'LEFT(fn.acName, 300)') }
                else { $sel = $sel.Replace('@@FNAME@@', 'NULL') }
            }
            if ($p.Join -eq 'GROUP') {
                if (Test-OLogTab $m 'tPA_UserGroup' @('anUserGroup', 'acName')) { $jn = ' LEFT JOIN ' + (Get-OLogTab $m 'tPA_UserGroup') + ' ug WITH (NOLOCK) ON ug.anUserGroup = u.anUserGroup'; $sel = $sel.Replace('@@GNAME@@', 'LEFT(ug.acName, 300)') }
                else { $sel = $sel.Replace('@@GNAME@@', 'NULL') }
            }
            $mk = $(if ($p.M) { $p.M } else { $p.S })
            Add-OLogPart $b $mk ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, " + $p.Cols + ") SELECT TOP (@max) '" + $p.S + "', LEFT(u._dl_TypeCh, 1), u._dl_LastCh, u._dl_UserCh, $sel" +
                ' FROM ' + (Get-OLogTab $m $p.T) + " u WITH (NOLOCK)$jn WHERE u._dl_LastCh IS NOT NULL" + (Get-OLogTc 'u._dl_LastCh' $f) + (Get-OLogUc 'u._dl_UserCh' $f) + ' ORDER BY u._dl_LastCh DESC')
        }
        # blagajna i nalozi za knjizenje: novi i zadnja izmjena
        foreach ($p in @(@{ S = 'CASH'; T = 'tHE_CashReg'; A = 'anValue'; T1 = 'acSubject' }, @{ S = 'ACCT'; T = 'tHE_AcctTrans'; A = 'anDebit'; T1 = $null })) {
            if (-not (Test-OLogTab $m $p.T @('acKey', 'anQId', 'acDocType', 'adTimeIns', 'anUserIns', 'adTimeChg', 'anUserChg', $p.A))) { continue }
            $tt = Get-OLogTab $m $p.T
            $t1 = $(if ($p.T1) { 'c.' + $p.T1 } else { 'NULL' })
            Add-OLogPart $b ($p.S + '_INS') ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, VrstaDok, T1, Iznos) SELECT TOP (@max) '" + $p.S + "_INS', 'N', c.adTimeIns, c.anUserIns, c.acKey, c.anQId, c.acDocType, $t1, c." + $p.A +
                " FROM $tt c WITH (NOLOCK) WHERE c.adTimeIns IS NOT NULL" + (Get-OLogTc 'c.adTimeIns' $f) + (Get-OLogUc 'c.anUserIns' $f) + ' ORDER BY c.adTimeIns DESC')
            Add-OLogPart $b ($p.S + '_LAST') ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, VrstaDok, T1, Iznos) SELECT TOP (@max) '" + $p.S + "_LAST', 'U', c.adTimeChg, c.anUserChg, c.acKey, c.anQId, c.acDocType, $t1, c." + $p.A +
                " FROM $tt c WITH (NOLOCK) WHERE c.adTimeChg > DATEADD(SECOND, 2, ISNULL(c.adTimeIns, '19000101'))" + (Get-OLogTc 'c.adTimeChg' $f) + (Get-OLogUc 'c.anUserChg' $f) + ' ORDER BY c.adTimeChg DESC')
        }
    }
    # --- obrisani zapisi (kada; ko - samo iz istorije, zato ne uz filter korisnika) ---
    if (-not $hasUser -and (Test-OLogTab $m 'tPA_PrimaryKeyStringDeletes' @('acTableName', 'acPrimaryKey', 'anQId', 'adCreated'))) {
        $c = $(if ($hasDoc) { " AND p.acTableName IN ('tHE_Move', 'tHE_Order') AND p.acPrimaryKey = @key" }
               elseif ($hasId) { " AND p.acTableName = 'tHE_SetItem' AND p.acPrimaryKey = @ident" }
               else { " AND p.acTableName IN ('tHE_Move', 'tHE_Order', 'tHE_SetItem', 'tHE_SetSubj', 'tHE_CashReg', 'tHE_AcctTrans')" + (Get-OLogTc 'p.adCreated' $f) })
        Add-OLogPart $b 'DEL_KEY' ("INSERT INTO #e (Izvor, Tip, Vrijeme, KorisnikId, Kljuc, QId, T1) SELECT TOP (@max) 'DEL_KEY', 'D', p.adCreated, NULL, LEFT(p.acPrimaryKey, 200), p.anQId, p.acTableName" +
            ' FROM ' + (Get-OLogTab $m 'tPA_PrimaryKeyStringDeletes') + " p WITH (NOLOCK) WHERE p.adCreated IS NOT NULL$c ORDER BY p.adCreated DESC")
    }

    # --- rezultat: 0 dogadjaji, 1 poruke izvora, 2 dokumenti, 3 nazivi vrsta dokumenata, 4 period otvaranja / ispisa ---
    [void]$b.Sb.Append("SELECT Izvor, Tip, Vrijeme, KorisnikId, Racunar, Kljuc, QId, Br, Ident, Naziv, VrstaDok, T1, T2, T3, Iznos, Cilj FROM #e;`r`n")
    [void]$b.Sb.Append("SELECT Izvor, Poruka, Broj, Najvise FROM #m;`r`n")
    [void]$b.Sb.Append("SELECT acKey, anQId, acDocType, acReceiver, acIssuer, anForPay, adTimeIns, anUserIns, Obrisan, Flags FROM #d;`r`n")
    if (Test-OLogTab $m 'tPA_SetDocType' @('acDocType', 'acName')) { [void]$b.Sb.Append('SELECT acDocType, acName FROM ' + (Get-OLogTab $m 'tPA_SetDocType') + " WITH (NOLOCK);`r`n") }
    else { [void]$b.Sb.Append("SELECT CAST(NULL AS char(4)) AS acDocType, CAST(NULL AS varchar(40)) AS acName WHERE 1 = 0;`r`n") }
    [void]$b.Sb.Append("SELECT @odEv AS OdEv, @doEv AS DoEv, @odRp AS OdRp, @doRp AS DoRp;`r`n")
    [void]$b.Sb.Append("DROP TABLE #e; DROP TABLE #m; DROP TABLE #d; DROP TABLE #di;`r`n")
    return @{ Sql = $b.Sb.ToString(); Parts = $b.Parts; Skip = $b.Skip; ModeH = $modeH; ModeI = $modeI }
}
function Get-OLogParams($f, $m) {
    $dp = { param($d) @{ Type = [System.Data.SqlDbType]::DateTime; Value = $(if ($null -eq $d) { $null } else { [datetime]$d }) } }
    return @{
        '@od' = (& $dp $f.Od); '@do' = (& $dp $f.Do); '@odEv' = (& $dp $f.OdEv); '@doEv' = (& $dp $f.DoEv); '@odRp' = (& $dp $f.OdRp); '@doRp' = (& $dp $f.DoRp)
        '@kor' = @{ Type = [System.Data.SqlDbType]::Int; Value = $(if ($null -eq $f.Kor) { $null } else { [int]$f.Kor }) }
        '@key' = (New-OVarchar $f.Key 13); '@view' = (New-OVarchar $f.View 20)
        '@viewLike' = (New-OVarchar $(if ($f.View) { '%' + $f.View + '%' } else { $null }) 40)
        '@ident' = (New-OVarchar $f.Ident 16); '@firma' = (New-OVarchar $m.Firma 30)
        '@max' = @{ Type = [System.Data.SqlDbType]::Int; Value = [int]$OLogMax }; '@maxDocs' = @{ Type = [System.Data.SqlDbType]::Int; Value = [int]$OLogMaxDocs }
    }
}

# ---------- rezultat -> tabela (uzastopne izmjene = jedna radnja, recenica sta je uradjeno) ----------
function New-OLogTable {
    $dt = New-Object System.Data.DataTable 'Logovi'
    foreach ($c in @(@('Vrijeme', [datetime]), @('Do', [datetime]), @('Korisnik', [string]), @('Login', [string]), @('KorisnikId', [int]), @('Radnja', [string]),
                     @('Objekat', [string]), @('Opis', [string]), @('Dokument', [string]), @('Ident', [string]), @('Racunar', [string]), @('Izvor', [string]),
                     @('Kind', [string]), @('Kljuc', [string]), @('QId', [int]), @('Cilj', [int]), @('Broj', [int]), @('Grp', [int]), @('Srch', [string]))) {
        [void]$dt.Columns.Add($c[0], $c[1])
    }
    return , $dt
}
# red dogadjaja iz SQL-a -> objekat (redoslijed kolona kao u SELECT ... FROM #e)
function ConvertTo-OLogEv($r) {
    return [pscustomobject]@{
        S = [string]$r[0]; Tp = (Get-OLogStr $r[1]).ToUpperInvariant(); T = [datetime]$r[2]; U = (Get-OLogInt $r[3]); R = (Get-OLogStr $r[4])
        K = (Get-OLogStr $r[5]); Q = (Get-OLogInt $r[6]); Br = (Get-OLogInt $r[7]); Id = (Get-OLogStr $r[8]); N = (Get-OLogStr $r[9]); Vd = (Get-OLogStr $r[10])
        T1 = (Get-OLogStr $r[11]); T2 = (Get-OLogStr $r[12]); T3 = (Get-OLogStr $r[13]); A = $(if ($r[14] -is [System.DBNull]) { $null } else { [double]$r[14] }); C = (Get-OLogInt $r[15])
    }
}
function Get-OLogObjKey($x, [string]$g) {
    switch ($g) {
        'CONTACT'   { if ($x.C -ge 0) { return [string]$x.C }; return 'q' + $x.Q }
        'AUTHO'     { return [string]$x.C }
        'GROUPPROF' { return [string]$x.C }
        'PARAM'     { return $x.T1 }
    }
    return $x.K
}
function Get-OLogDocTypeName($ctx, [string]$code) {
    $c = $code.Trim()
    if (-not $c) { return '' }
    $n = $ctx.Types[$c]
    if ($n) { return $n }
    return ''
}
# kupac / dobavljac / iz -> u (Flags: 1 = primalac je nasa firma ili skladiste, 2 = izdavalac)
function Get-OLogPartner([string]$recv, [string]$iss, $flags) {
    $fl = $(if ($null -eq $flags) { -1 } else { [int]$flags })
    if ($fl -eq 2 -and $recv) { return 'kupac ' + $recv }
    if ($fl -eq 1 -and $iss) { return 'dobavljač ' + $iss }
    if ($recv -and $iss -and $recv -ne $iss) { return "$iss → $recv" }
    if ($recv) { return $recv }
    return $iss
}
function Format-OLogDocRef($ctx, [string]$key, [string]$type) {
    $v = ConvertTo-OLogView $key
    $code = $(if ($type) { $type.Trim() } elseif ($key.Length -ge 6) { $key.Substring(2, 4) } else { '' })
    $n = Get-OLogDocTypeName $ctx $code
    return $(if ($n) { "$v ($n)" } else { $v })
}
function Get-OLogIdentList($list) {
    $a = @($list | Select-Object -First 3)
    if ($a.Count -eq 0) { return '' }
    return ' (' + ($a -join ', ') + $(if (@($list).Count -gt 3) { ', …' } else { '' }) + ')'
}
function Add-OLogIdent($list, [string]$id) { if ($id -and -not $list.Contains($id)) { [void]$list.Add($id) } }

# jedna radnja nad dokumentom (zaglavlje, stavke, placanja) -> @{ Radnja; Objekat; Opis; Dokument; Ident; Izvor }
function Format-OLogDocSession($s, $ctx) {
    $ins = $null; $info = $null; $hdrU = 0; $hdrD = $false; $last = $false; $pay = 0
    $itU = @{}; $itD = @{}; $itA = @{}
    $tabs = New-Object System.Collections.ArrayList
    foreach ($x in $s.E) {
        $tb = $OLogTabOf[$x.S]; if ($tb -and -not $tabs.Contains($tb)) { [void]$tabs.Add($tb) }
        $iid = $(if ($x.Q -gt 0) { 'q' + $x.Q } else { 'n' + $x.Br })
        switch ($x.S) {
            'MOVE_INS'      { $ins = $x }
            'MOVE_UNDO'     { if ($x.Tp -eq 'D') { $hdrD = $true; $info = $x } else { $hdrU++; if ($null -eq $info) { $info = $x } } }
            'MOVE_LAST'     { $last = $true }
            'MOVEITEM_UNDO' { if ($x.Tp -eq 'D') { $itD[$iid] = $x } elseif (-not $itU.ContainsKey($iid)) { $itU[$iid] = $x } }
            'MOVEITEM_LAST' { if (-not $itU.ContainsKey($iid)) { $itU[$iid] = $x } }
            'MOVEITEM_ADD'  { $itA[$iid] = $x }
            default         { $pay++ }
        }
    }
    # ista stavka: dodana pa obrisana / dodana pa izmijenjena / izmijenjena pa obrisana -> jednom, kao krajnji ishod
    $itAD = @{}; $itAU = @{}
    foreach ($k in @($itD.Keys)) {
        if ($itA.ContainsKey($k)) { $itAD[$k] = $itA[$k]; $itA.Remove($k); $itD.Remove($k) }
        if ($itU.ContainsKey($k)) { $itU.Remove($k) }
    }
    foreach ($k in @($itA.Keys)) { if ($itU.ContainsKey($k)) { $itAU[$k] = $itU[$k]; $itU.Remove($k) } }
    # identi stavki redom kojim su mijenjane (ne redom kljuceva u tabeli)
    $idsOf = {
        param($h)
        $l = New-Object System.Collections.ArrayList
        foreach ($x in $s.E) { $k = $(if ($x.Q -gt 0) { 'q' + $x.Q } else { 'n' + $x.Br }); if ($x.Id -and $h.ContainsKey($k)) { Add-OLogIdent $l $x.Id } }
        return , $l
    }
    $d = $ctx.Docs[$s.K]
    $type = $(if ($null -ne $d -and $d.Type) { $d.Type } elseif ($null -ne $info) { $info.Vd } else { '' })
    $recv = $(if ($null -ne $d -and $d.Recv) { $d.Recv } elseif ($null -ne $info) { $info.T1 } else { '' })
    $iss = $(if ($null -ne $d -and $d.Iss) { $d.Iss } elseif ($null -ne $info) { $info.T2 } else { '' })
    $amt = $(if ($null -ne $d -and $null -ne $d.Amt) { $d.Amt } elseif ($null -ne $info) { $info.A } else { $null })
    $fl = $(if ($null -ne $d) { $d.Flags } else { $null })
    $ref = Format-OLogDocRef $ctx $s.K $type
    $partner = Get-OLogPartner $recv $iss $fl
    $tail = $(if ($partner) { ', ' + $partner } else { '' }) + $(if ($null -ne $amt) { ', iznos ' + (Format-OLogNum $amt) } else { '' })
    $nU = $itU.Count; $nD = $itD.Count; $nA = $itA.Count; $nAU = $itAU.Count; $nAD = $itAD.Count
    $pU = $(if ($nU -gt 0) { "$nU " + (Get-OLogForm $nU 'stavka izmijenjena' 'stavke izmijenjene' 'stavki izmijenjeno') + (Get-OLogIdentList (& $idsOf $itU)) } else { '' })
    $pD = $(if ($nD -gt 0) { "$nD " + (Get-OLogForm $nD 'stavka obrisana' 'stavke obrisane' 'stavki obrisano') + (Get-OLogIdentList (& $idsOf $itD)) } else { '' })
    $parts = New-Object System.Collections.ArrayList
    $idents = New-Object System.Collections.ArrayList
    foreach ($h in @($itU, $itA, $itD, $itAU, $itAD)) { foreach ($i in (& $idsOf $h)) { Add-OLogIdent $idents $i } }
    $ident = $(if ($idents.Count -eq 1) { [string]$idents[0] } elseif ($ctx.Ident) { $ctx.Ident } else { '' })
    $r = @{ Objekat = 'Dokument'; Dokument = (ConvertTo-OLogView $s.K); Ident = $ident; Izvor = ($tabs -join ', ') }
    if ($null -ne $ins) {
        $r.Radnja = 'Novo'
        $r.Opis = "Kreiran dokument $ref$tail" + $(if ($nA -gt 0) { ", $nA " + (Get-OLogForm $nA 'stavka' 'stavke' 'stavki') } else { '' })
        # tokom unosa: izmjene stavki (i dodanih), obrisane stavke (i dodane pa obrisane), placanje
        $nX = $nU + $nAU; $nY = $nD + $nAD
        if ($nX -gt 0) { [void]$parts.Add("$nX " + (Get-OLogForm $nX 'stavka izmijenjena' 'stavke izmijenjene' 'stavki izmijenjeno') + (Get-OLogIdentList ((& $idsOf $itU) + (& $idsOf $itAU)))) }
        if ($nY -gt 0) { [void]$parts.Add("$nY " + (Get-OLogForm $nY 'stavka obrisana' 'stavke obrisane' 'stavki obrisano') + (Get-OLogIdentList ((& $idsOf $itD) + (& $idsOf $itAD)))) }
        if ($pay -gt 0) { [void]$parts.Add('plaćanje') }
        if ($parts.Count -gt 0) { $r.Opis += '; tokom unosa: ' + ($parts -join ', ') }
    } elseif ($hdrD) {
        $r.Radnja = 'Brisanje'
        $nAll = $nD + $nU + $nAD
        $r.Opis = "Obrisan dokument $ref$tail" + $(if ($nAll -gt 0) { ", $nAll " + (Get-OLogForm $nAll 'stavka' 'stavke' 'stavki') } else { '' })
    } else {
        $r.Radnja = 'Izmjena'
        if ($hdrU -gt 0) { [void]$parts.Add('zaglavlje') }
        if ($pU) { [void]$parts.Add($pU) }
        if ($nA -gt 0) { [void]$parts.Add("$nA " + (Get-OLogForm $nA 'stavka dodana' 'stavke dodane' 'stavki dodano') + (Get-OLogIdentList (& $idsOf $itA))) }
        if ($pD) { [void]$parts.Add($pD) }
        if ($nAD -gt 0) { [void]$parts.Add("$nAD " + (Get-OLogForm $nAD 'stavka dodana pa obrisana' 'stavke dodane pa obrisane' 'stavki dodano pa obrisano') + (Get-OLogIdentList (& $idsOf $itAD))) }
        if ($pay -gt 0) { [void]$parts.Add('plaćanje') }
        if ($parts.Count -eq 0 -and $last) {
            $r.Opis = "Izmijenjen dokument $ref$tail – zadnja izmjena" + $(if ($ctx.UndoHdr) { ' (nema je u istoriji Pantheona: izmjena van Pantheona, npr. Cer IT ili SQL)' } else { '' })
        } else {
            $r.Opis = "Izmijenjen dokument $ref" + $(if ($parts.Count -gt 0) { ': ' + ($parts -join ', ') } else { '' })
        }
    }
    return $r
}
# blagajna: isti princip kao dokument (zaglavlje + stavke)
function Format-OLogCashSession($s, $ctx) {
    $ins = $null; $hdrU = 0; $hdrD = $false; $last = $false; $info = $null; $itU = @{}; $itD = @{}
    $tabs = New-Object System.Collections.ArrayList
    foreach ($x in $s.E) {
        $tb = $OLogTabOf[$x.S]; if ($tb -and -not $tabs.Contains($tb)) { [void]$tabs.Add($tb) }
        switch ($x.S) {
            'CASH_INS'      { $ins = $x; $info = $x }
            'CASH_LAST'     { $last = $true; if ($null -eq $info) { $info = $x } }
            'CASH_UNDO'     { if ($x.Tp -eq 'D') { $hdrD = $true } else { $hdrU++ }; if ($null -eq $info -or $x.Tp -eq 'D') { $info = $x } }
            'CASHITEM_UNDO' { if ($x.Tp -eq 'D') { $itD['n' + $x.Br] = $x } else { $itU['n' + $x.Br] = $x } }
        }
    }
    $ref = Format-OLogDocRef $ctx $s.K $(if ($null -ne $info) { $info.Vd } else { '' })
    $tail = $(if ($null -ne $info -and $info.T1) { ', ' + $info.T1 } else { '' }) + $(if ($null -ne $info -and $null -ne $info.A) { ', iznos ' + (Format-OLogNum $info.A) } else { '' })
    $parts = New-Object System.Collections.ArrayList
    if ($hdrU -gt 0) { [void]$parts.Add('zaglavlje') }
    if ($itU.Count -gt 0) { [void]$parts.Add("$($itU.Count) " + (Get-OLogForm $itU.Count 'stavka izmijenjena' 'stavke izmijenjene' 'stavki izmijenjeno')) }
    if ($itD.Count -gt 0 -and -not $hdrD) { [void]$parts.Add("$($itD.Count) " + (Get-OLogForm $itD.Count 'stavka obrisana' 'stavke obrisane' 'stavki obrisano')) }
    $r = @{ Objekat = 'Blagajna'; Dokument = (ConvertTo-OLogView $s.K); Ident = ''; Izvor = ($tabs -join ', ') }
    if ($null -ne $ins) { $r.Radnja = 'Novo'; $r.Opis = "Kreiran blagajnički dokument $ref$tail" }
    elseif ($hdrD) { $r.Radnja = 'Brisanje'; $r.Opis = "Obrisan blagajnički dokument $ref$tail" }
    else {
        $r.Radnja = 'Izmjena'
        $r.Opis = "Izmijenjen blagajnički dokument $ref" + $(if ($parts.Count -gt 0) { ': ' + ($parts -join ', ') } elseif ($last) { ' – zadnja izmjena' } else { '' })
    }
    return $r
}
# ostale radnje sa istorijom (subjekat, kontakt / korisnik, prava, vrsta dokumenta, parametri)
function Format-OLogOtherSession($s, $ctx) {
    $nU = 0; $nD = 0; $ins = $null; $first = $s.E[0]
    $tabs = New-Object System.Collections.ArrayList
    $names = New-Object System.Collections.ArrayList
    foreach ($x in $s.E) {
        $tb = $OLogTabOf[$x.S]; if ($tb -and -not $tabs.Contains($tb)) { [void]$tabs.Add($tb) }
        if ($x.S -like '*_INS') { $ins = $x } elseif ($x.Tp -eq 'D') { $nD++ } else { $nU++ }
        $nm = $(if ($x.N) { $x.N } else { $x.K }); Add-OLogIdent $names $nm
    }
    $r = @{ Dokument = ''; Ident = ''; Izvor = ($tabs -join ', ') }
    $r.Radnja = $(if ($null -ne $ins) { 'Novo' } elseif ($nD -gt 0 -and $nU -eq 0) { 'Brisanje' } else { 'Izmjena' })
    $times = $(if ($s.E.Count -gt 1) { " ($($s.E.Count) " + (Get-OLogForm $s.E.Count 'snimanje' 'snimanja' 'snimanja') + ')' } else { '' })
    switch ($s.G) {
        'SUBJ' {
            $r.Objekat = 'Subjekat'
            $nm = $(if ($first.N -and $first.N -ne $first.K) { " – $($first.N)" } else { '' })
            $r.Opis = $(switch ($r.Radnja) { 'Novo' { "Kreiran subjekat $($s.K)$nm" } 'Brisanje' { "Obrisan subjekat $($s.K)$nm" } default { "Izmijenjen subjekat $($s.K)$nm$times" } })
        }
        'CONTACT' {
            $who = Format-OLogName $first.N
            $isUser = [bool]$first.K
            $r.Objekat = $(if ($isUser) { 'Korisnik' } else { 'Kontakt' })
            $what = $(if ($isUser) { "korisnik Pantheona $who ($($first.K))" } else { "kontakt $who" + $(if ($first.T1) { " (subjekat $($first.T1))" } else { '' }) })
            $r.Opis = $(switch ($r.Radnja) { 'Novo' { "Kreiran $what" } 'Brisanje' { "Obrisan $what" } default { "Izmijenjen $what$times" } })
        }
        'AUTHO' {
            $tu = Get-OLogUser ([int]$s.K)
            $r.Objekat = 'Prava korisnika'
            $n = $nU + $nD
            $lst = Get-OLogIdentList $names
            if ($nD -gt 0 -and $nU -eq 0) { $r.Opis = "Oduzeta prava korisniku $($tu.Name): $nD " + (Get-OLogForm $nD 'funkcija' 'funkcije' 'funkcija') + $lst }
            elseif ($nD -gt 0) { $r.Opis = "Izmijenjena prava korisniku $($tu.Name): $nU izmijenjeno, $nD oduzeto" + $lst }
            else { $r.Opis = "Izmijenjena prava korisniku $($tu.Name): $n " + (Get-OLogForm $n 'funkcija' 'funkcije' 'funkcija') + $lst }
        }
        'GROUPPROF' {
            $r.Objekat = 'Prava grupe'
            $gn = $(if ($first.N) { $first.N } else { 'grupa ' + $s.K })
            $r.Opis = "Izmijenjena prava grupe $gn" + ": $($s.E.Count) " + (Get-OLogForm $s.E.Count 'stavka' 'stavke' 'stavki')
        }
        'AUTHOFUNC' {
            $r.Objekat = 'Funkcija ovlašćenja'
            $r.Opis = $(if ($r.Radnja -eq 'Brisanje') { 'Obrisana' } else { 'Izmijenjena' }) + " funkcija ovlašćenja $($s.K)" + $(if ($first.N) { " – $($first.N)" } else { '' })
        }
        'DOCTYPE' {
            $r.Objekat = 'Vrsta dokumenta'
            $r.Opis = $(if ($r.Radnja -eq 'Brisanje') { "Obrisana vrsta dokumenta $($s.K)" } else { "Izmijenjena podešavanja vrste dokumenta $($s.K)" }) + $(if ($first.N) { " – $($first.N)" } else { '' }) + $times
        }
        'PARAM' {
            $r.Objekat = 'Parametri'
            $pn = $OLogParamName[$s.K]; if (-not $pn) { $pn = $s.K }
            $r.Opis = "Izmijenjeni parametri Pantheona – $pn$times"
        }
        default { $r.Objekat = $s.G; $r.Opis = "Izmjena ($($s.G)) $($s.K)" }
    }
    return $r
}
# pojedinacni zapisi (prijava, otvaranje, ispis, artikal, narudzbenica, nalog, obrisani zapis)
function Format-OLogSingle($x, $ctx) {
    $r = @{ Dokument = ''; Ident = ''; Izvor = [string]$OLogTabOf[$x.S]; Objekat = '' }
    switch ($x.S) {
        'SYSLOG' {
            $r.Objekat = 'Pantheon'
            switch ($x.Tp) {
                'I' { $r.Radnja = 'Prijava'; $r.Opis = 'Prijava u Pantheon' }
                'O' { $r.Radnja = 'Odjava'; $r.Opis = 'Odjava iz Pantheona' }
                'U' { $r.Radnja = 'Sistem'; $r.Opis = 'Nadogradnja baze Pantheona' + $(if ($x.T1) { " ($($x.T1))" } else { '' }) }
                default { $r.Radnja = 'Sistem'; $r.Opis = "Sistemski zapis Pantheona (oznaka $($x.Tp))" }
            }
        }
        'EVENT' {
            $r.Radnja = 'Otvaranje'
            $cap = $x.T1; $cls = $x.T2; $tab = $(if ($x.T3) { ", kartica $($x.T3)" } else { '' }); $nav = $x.K
            if ($cls -eq 'TfrPreviewForm') {
                $r.Objekat = 'Ispis'
                $r.Opis = "Otvoren pregled ispisa: $cap"
                if ($cap -match '(\d{2}-[0-9A-Z]{4}-\d{6,7})') { $r.Dokument = $Matches[1] }
            } elseif ($nav -match '^\d{2}-[0-9A-Z]{4}-[0-9?]{6,7}$') {
                $r.Objekat = 'Dokument'
                if ($nav.Contains('?')) { $r.Opis = "Otvoreno: $cap (unos novog dokumenta$tab)" }
                else { $r.Opis = "Otvoreno: $cap (dokument $nav$tab)"; $r.Dokument = $nav }
            } elseif ($cls -like 'TSifMS*' -and $nav) {
                $r.Objekat = 'Artikal'; $r.Ident = $nav
                $r.Opis = "Otvoreno: $cap (artikal $nav" + $(if ($x.N) { " – $($x.N)" } else { '' }) + "$tab)"
            } elseif ($nav) {
                $r.Objekat = $(if ($cls -eq 'TSifSubj') { 'Subjekat' } else { 'Forma' })
                $r.Opis = "Otvoreno: $cap ($nav$tab)"
            } else {
                $r.Objekat = 'Forma'
                $r.Opis = "Otvoreno: $cap" + $(if ($x.T3) { " (kartica $($x.T3))" } else { '' })
            }
            if (-not $cap) { $r.Opis = $r.Opis.Replace('Otvoreno: ', 'Otvoreno: ' + $cls) }
        }
        'REPORT' {
            $r.Radnja = 'Ispis'; $r.Objekat = 'Ispis'
            $nm = $(if ($x.T2) { "$($x.T1) – $($x.T2)" } else { $x.T1 })
            if ($x.K -match '^\d{2}[0-9A-Z]{4}\d{7}$') { $r.Dokument = ConvertTo-OLogView $x.K }
            $r.Opis = "Ispis: $nm" + $(if ($r.Dokument) { " (dokument $($r.Dokument))" } elseif ($x.K) { " (parametar $($x.K))" } else { '' })
        }
        'ORDER_INS' {
            $r.Radnja = 'Novo'; $r.Objekat = 'Narudžbenica'; $r.Dokument = ConvertTo-OLogView $x.K
            $p = Get-OLogPartner $x.T1 '' 2
            $r.Opis = 'Kreirana narudžbenica ' + (Format-OLogDocRef $ctx $x.K $x.Vd) + $(if ($p) { ", $p" } else { '' }) + $(if ($null -ne $x.A) { ', iznos ' + (Format-OLogNum $x.A) } else { '' })
        }
        'ORDER_LAST' {
            $r.Radnja = 'Izmjena'; $r.Objekat = 'Narudžbenica'; $r.Dokument = ConvertTo-OLogView $x.K
            $r.Opis = 'Izmijenjena narudžbenica ' + (Format-OLogDocRef $ctx $x.K $x.Vd) + ' – zadnja izmjena (Pantheon ne čuva istoriju narudžbenica)'
        }
        'ART_INS' { $r.Radnja = 'Novo'; $r.Objekat = 'Artikal'; $r.Ident = $x.K; $r.Opis = "Kreiran artikal $($x.K)" + $(if ($x.N) { " – $($x.N)" } else { '' }) }
        'ART_LAST' { $r.Radnja = 'Izmjena'; $r.Objekat = 'Artikal'; $r.Ident = $x.K; $r.Opis = "Izmijenjen artikal $($x.K)" + $(if ($x.N) { " – $($x.N)" } else { '' }) + ' (zadnja izmjena; Pantheon ne čuva istoriju artikala)' }
        'PRICE_LAST' {
            $r.Radnja = 'Izmjena'; $r.Objekat = 'Cijena artikla'; $r.Ident = $x.K
            $r.Opis = "Izmijenjena cijena artikla $($x.K) u objektu $($x.T1)" + $(if ($null -ne $x.A) { ': MP cijena ' + (Format-OLogNum $x.A) } else { '' }) + ' (zadnja izmjena)'
        }
        'ACCT_INS' { $r.Radnja = 'Novo'; $r.Objekat = 'Nalog za knjiženje'; $r.Dokument = ConvertTo-OLogView $x.K; $r.Opis = 'Kreiran nalog za knjiženje ' + (Format-OLogDocRef $ctx $x.K $x.Vd) }
        'ACCT_LAST' { $r.Radnja = 'Izmjena'; $r.Objekat = 'Nalog za knjiženje'; $r.Dokument = ConvertTo-OLogView $x.K; $r.Opis = 'Izmijenjen nalog za knjiženje ' + (Format-OLogDocRef $ctx $x.K $x.Vd) + ' (zadnja izmjena)' }
        'DEL_KEY' {
            $r.Radnja = 'Brisanje'
            $who = ' (Pantheon ne bilježi ko je obrisao)'
            switch ($x.T1) {
                'tHE_Move'      { $r.Objekat = 'Dokument'; $r.Dokument = ConvertTo-OLogView $x.K; $r.Opis = 'Obrisan dokument ' + (Format-OLogDocRef $ctx $x.K '') + $who }
                'tHE_Order'     { $r.Objekat = 'Narudžbenica'; $r.Dokument = ConvertTo-OLogView $x.K; $r.Opis = 'Obrisana narudžbenica ' + (Format-OLogDocRef $ctx $x.K '') + $who }
                'tHE_SetItem'   { $r.Objekat = 'Artikal'; $r.Ident = $x.K; $r.Opis = "Obrisan artikal $($x.K)$who" }
                'tHE_SetSubj'   { $r.Objekat = 'Subjekat'; $r.Opis = "Obrisan subjekat $($x.K)$who" }
                'tHE_CashReg'   { $r.Objekat = 'Blagajna'; $r.Dokument = ConvertTo-OLogView $x.K; $r.Opis = 'Obrisan blagajnički dokument ' + (ConvertTo-OLogView $x.K) + $who }
                'tHE_AcctTrans' { $r.Objekat = 'Nalog za knjiženje'; $r.Dokument = ConvertTo-OLogView $x.K; $r.Opis = 'Obrisan nalog za knjiženje ' + (ConvertTo-OLogView $x.K) + $who }
                default         { $r.Objekat = $x.T1; $r.Opis = "Obrisan zapis $($x.K) ($($x.T1))$who" }
            }
        }
        default { $r.Radnja = 'Sistem'; $r.Objekat = $x.S; $r.Opis = "$($x.S) $($x.K)" }
    }
    return $r
}
# vrsta zapisa za prozor detalja (sta se moze dodatno ucitati)
function Get-OLogKind($x, [string]$g) {
    if ($g) { return $g }
    switch ($x.S) {
        'ORDER_INS' { return 'ORDER' } 'ORDER_LAST' { return 'ORDER' }
        'ART_INS' { return 'ART' } 'ART_LAST' { return 'ART' } 'PRICE_LAST' { return 'ART' }
        'ACCT_INS' { return 'ACCT' } 'ACCT_LAST' { return 'ACCT' }
        'DEL_KEY' { if ($x.T1 -eq 'tHE_Move') { return 'DOC' }; if ($x.T1 -eq 'tHE_Order') { return 'ORDER' }; if ($x.T1 -eq 'tHE_SetSubj') { return 'SUBJ' }; return 'DEL' }
    }
    return $x.S
}
# niz dogadjaja -> hronoloski (brzo: sortiranje po tick-ovima)
function Sort-OLogEv($list) {
    $a = @($list)
    $n = $a.Count
    $ticks = New-Object 'long[]' $n
    $items = New-Object 'object[]' $n
    for ($i = 0; $i -lt $n; $i++) { $ticks[$i] = $a[$i].T.Ticks; $items[$i] = $a[$i] }
    [Array]::Sort([Array]$ticks, [Array]$items)        # [Array]: ne genericka verzija (ona bi sortirala kopiju niza)
    return , $items
}
# prazan dogadjaj (isti oblik kao red iz SQL-a: ConvertTo-OLogEv)
function New-OLogEv([string]$src, [string]$tp, [datetime]$t, [int]$u) {
    return [pscustomobject]@{ S = $src; Tp = $tp; T = $t; U = $u; R = ''; K = ''; Q = -1; Br = -1; Id = ''; N = ''; Vd = ''; T1 = ''; T2 = ''; T3 = ''; A = $null; C = -1 }
}
# radnja (grupa) ili pojedinacni zapis -> recenica
function Format-OLogAny($o, $ctx) {
    if ($o.G) { switch ($o.G) { 'DOC' { return (Format-OLogDocSession $o $ctx) } 'CASH' { return (Format-OLogCashSession $o $ctx) } default { return (Format-OLogOtherSession $o $ctx) } } }
    return (Format-OLogSingle $o $ctx)
}
# hronoloski dogadjaji -> radnje: uzastopni zapisi iste grupe, istog zapisa i korisnika (razmak do $OLogGap s) = jedna radnja.
# Zadnja izmjena bez istorije se izbacuje ako u isto vrijeme postoji red istorije (to je ista izmjena iz Pantheona), a obrisan
# kljuc ako postoji red istorije za brisanje (tamo se vidi i ko je obrisao). Vraca @{ Order = radnje; Singles = pojedinacni }.
function Group-OLogEvents($items) {
    # zadnja izmjena bez istorije: izbaci ako postoji red istorije u isto vrijeme (to je ista izmjena iz Pantheona)
    $undoAt = @{}; $delAt = @{}
    foreach ($x in $items) {
        if ($x.S -eq 'MOVE_UNDO' -or $x.S -eq 'CASH_UNDO' -or $x.S -eq 'SUBJ_UNDO') {
            $k = $x.S.Substring(0, 4) + '|' + $x.K
            if (-not $undoAt.ContainsKey($k)) { $undoAt[$k] = New-Object System.Collections.ArrayList }
            [void]$undoAt[$k].Add($x.T)
            if ($x.Tp -eq 'D') { $delAt[$k] = $x.T }
        }
    }
    $near = {
        param([string]$k, [datetime]$t, [int]$sec)
        $l = $undoAt[$k]
        if ($null -eq $l) { return $false }
        foreach ($u in $l) { if ([Math]::Abs(($u - $t).TotalSeconds) -le $sec) { return $true } }
        return $false
    }
    $buckets = @{}
    $order = New-Object System.Collections.ArrayList
    $singles = New-Object System.Collections.ArrayList
    foreach ($x in $items) {
        if ($x.S -eq 'MOVE_LAST' -and (& $near ('MOVE|' + $x.K) $x.T 3)) { continue }
        if ($x.S -eq 'CASH_LAST' -and (& $near ('CASH|' + $x.K) $x.T 3)) { continue }
        if ($x.S -eq 'DEL_KEY') {
            $pre = $(switch ($x.T1) { 'tHE_Move' { 'MOVE' } 'tHE_CashReg' { 'CASH' } 'tHE_SetSubj' { 'SUBJ' } default { '' } })
            if ($pre -and $delAt.ContainsKey("$pre|$($x.K)") -and [Math]::Abs(($delAt["$pre|$($x.K)"] - $x.T).TotalSeconds) -le 60) { continue }
        }
        $g = $OLogGrpOf[$x.S]
        if (-not $g) { [void]$singles.Add($x); continue }
        $bk = $g + '|' + (Get-OLogObjKey $x $g) + '|' + $x.U
        $cur = $buckets[$bk]
        if ($null -eq $cur -or ($x.T - $cur.To).TotalSeconds -gt $OLogGap) {
            $cur = [pscustomobject]@{ G = $g; K = (Get-OLogObjKey $x $g); U = $x.U; From = $x.T; To = $x.T; E = (New-Object System.Collections.ArrayList) }
            $buckets[$bk] = $cur
            [void]$order.Add($cur)
        }
        [void]$cur.E.Add($x); $cur.To = $x.T
    }
    return @{ Order = $order; Singles = $singles }
}
# sve iz rezultata SQL-a: $ds.Tables 0 dogadjaji, 1 poruke, 2 dokumenti, 3 vrste dokumenata, 4 period otvaranja / ispisa
function Convert-OLogResult($ds, $f, $q) {
    $ctx = @{ Docs = @{}; Types = @{}; UndoHdr = [bool]$q.ModeH; UndoItem = [bool]$q.ModeI; Ident = $f.Ident }
    foreach ($r in $ds.Tables[2].Rows) {
        $k = Get-OLogStr $r['acKey']
        $ctx.Docs[$k] = @{ Type = (Get-OLogStr $r['acDocType']); Recv = (Get-OLogStr $r['acReceiver']); Iss = (Get-OLogStr $r['acIssuer'])
                          Amt = $(if ($r['anForPay'] -is [System.DBNull]) { $null } else { [double]$r['anForPay'] }); Flags = $(if ($r['Flags'] -is [System.DBNull]) { $null } else { [int]$r['Flags'] })
                          Del = [bool]$r['Obrisan']; Ins = $(if ($r['adTimeIns'] -is [System.DBNull]) { $null } else { [datetime]$r['adTimeIns'] }); InsU = (Get-OLogInt $r['anUserIns']) }
    }
    if ($ds.Tables.Count -gt 3) { foreach ($r in $ds.Tables[3].Rows) { $c = Get-OLogStr $r['acDocType']; if ($c) { $ctx.Types[$c] = Get-OLogStr $r['acName'] } } }
    # dogadjaji, hronoloski (brzo sortiranje po tick-ovima)
    $rows = $ds.Tables[0].Rows
    $n = $rows.Count
    $ticks = New-Object 'long[]' $n
    $items = New-Object 'object[]' $n
    for ($i = 0; $i -lt $n; $i++) { $x = ConvertTo-OLogEv $rows[$i]; $ticks[$i] = $x.T.Ticks; $items[$i] = $x }
    [Array]::Sort([Array]$ticks, [Array]$items)        # [Array]: ne genericka verzija (ona bi sortirala kopiju niza)
    $gr = Group-OLogEvents $items
    $order = $gr.Order; $singles = $gr.Singles
    # tabela
    $dt = New-OLogTable
    $groups = @{}
    $ctr = @{ N = 0 }
    $addRow = {
        param($from, $to, [int]$uid, [string]$racunar, $fm, [string]$kind, [string]$key, [int]$qid, [int]$cilj, [int]$cnt, $obj)
        $u = Get-OLogUser $uid
        $kor = $(if ($uid -lt 0) { '—' } else { $u.Name })
        $ctr.N++
        $id = $ctr.N
        $groups[$id] = $obj
        $srch = ConvertTo-OLogSrch ($kor + ' ' + $u.Login + ' ' + $fm.Radnja + ' ' + $fm.Objekat + ' ' + $fm.Opis + ' ' + $fm.Dokument + ' ' + $fm.Ident + ' ' + $racunar)
        [void]$dt.Rows.Add(@($from, $to, $kor, $u.Login, $uid, $fm.Radnja, $fm.Objekat, $fm.Opis, $fm.Dokument, $fm.Ident, $racunar, $fm.Izvor, $kind, $key, $qid, $cilj, $cnt, $id, $srch))
    }
    foreach ($s in $order) {
        $fm = $(switch ($s.G) { 'DOC' { Format-OLogDocSession $s $ctx } 'CASH' { Format-OLogCashSession $s $ctx } default { Format-OLogOtherSession $s $ctx } })
        $q0 = -1; foreach ($x in $s.E) { if ($x.Q -gt 0) { $q0 = $x.Q; break } }
        $ci = $(if ($s.G -eq 'AUTHO' -or $s.G -eq 'GROUPPROF' -or $s.G -eq 'CONTACT') { Get-OLogInt $s.E[0].C } else { -1 })
        & $addRow $s.From $s.To $s.U '' $fm $s.G $s.K $q0 $ci $s.E.Count $s
    }
    foreach ($x in $singles) {
        $fm = Format-OLogSingle $x $ctx
        & $addRow $x.T $x.T $x.U $x.R $fm (Get-OLogKind $x '') $x.K $x.Q $x.C 1 $x
    }
    $dt.DefaultView.Sort = 'Vrijeme DESC'
    # poruke izvora: ogranicen broj, greske, preskoceno
    $notes = New-Object System.Collections.ArrayList
    $errs = New-Object System.Collections.ArrayList
    foreach ($r in $ds.Tables[1].Rows) {
        $src = [string]$r['Izvor']
        $nm = $OLogSrcName[($src -split ' ')[0]]; if (-not $nm) { $nm = $src }
        if ($r['Poruka'] -isnot [System.DBNull] -and ([string]$r['Poruka']).Trim()) { [void]$errs.Add("$nm – greška: " + ([string]$r['Poruka']).Trim()); continue }
        $cnt = Get-OLogInt $r['Broj']; $mx = Get-OLogInt $r['Najvise']
        if ($mx -gt 1 -and $cnt -ge $mx) { [void]$notes.Add("$nm`: prikazano $(Format-OLogNum $mx 0) najnovijih (ima ih još)") }
    }
    $rng = $null
    if ($ds.Tables.Count -gt 4 -and $ds.Tables[4].Rows.Count -gt 0) { $rng = $ds.Tables[4].Rows[0] }
    return @{ Table = $dt; Groups = $groups; Notes = $notes; Errors = $errs; Range = $rng; Ctx = $ctx; Raw = $ds.Tables[0].Rows.Count }
}

# ---------- filteri sa stranice ----------
function Get-OLogPeriodSaved { $s = [string]$state.IniSaved['Operacije/LogoviPeriod']; if ($ODocPeriods -contains $s) { return $s }; return 'Danas' }
function Set-OLogPeriod {
    $p = [string]$olCmbPeriod.SelectedItem
    $custom = ($p -eq 'Opciono')
    foreach ($pn in @($olPnlFrom, $olPnlTo)) { Show-Visible $pn $custom }
    if ($p -eq $ODocPeriodAny) { $olPeriodInfo.Text = 'svi datumi'; return }
    if (-not $custom) {
        $r = Get-ODocPeriodRange $p (Get-Date)
        if ($null -ne $r) { $olFrom.Text = $r[0].ToString('dd.MM.yyyy'); $olTo.Text = $r[1].ToString('dd.MM.yyyy') }
    }
    $olPeriodInfo.Text = $(if ($custom) { '' } elseif ($olFrom.Text -eq $olTo.Text) { $olFrom.Text } else { "$($olFrom.Text) – $($olTo.Text)" })
}
function Get-OLogFilterInput {
    Set-OLogPeriod
    $p = [string]$olCmbPeriod.SelectedItem
    $f = @{ Od = $null; Do = $null; Kor = $null; KorTxt = ''; Key = ''; View = ''; Ident = ''; Period = $p; OdEv = $null; DoEv = $null; OdRp = $null; DoRp = $null; Notes = (New-Object System.Collections.ArrayList) }
    if ($p -ne $ODocPeriodAny) {
        $a = ConvertTo-ODate $olFrom.Text; $b = ConvertTo-ODate $olTo.Text
        if (-not $a.Ok -or $null -eq $a.Value) { Set-Msg $olStatus 'Datum od nije ispravan (npr. 01.12.2026).' 'err'; [void]$olFrom.Focus(); return $null }
        if (-not $b.Ok) { Set-Msg $olStatus 'Datum do nije ispravan (npr. 31.12.2026).' 'err'; [void]$olTo.Focus(); return $null }
        $f.Od = ([datetime]$a.Value).Date
        if ($null -ne $b.Value) { $f.Do = ([datetime]$b.Value).Date.AddDays(1) }
        if ($null -ne $f.Do -and $f.Do -le $f.Od) { Set-Msg $olStatus 'Datum do je prije datuma od.' 'err'; [void]$olTo.Focus(); return $null }
    }
    $ut = $olUser.Text.Trim()
    if ($ut -and $ut -ne $OLogAllUsers) {
        $id = Find-OLogUserId $ut
        if ($null -eq $id) { Set-Msg $olStatus "Korisnik '$ut' nije pronađen – izaberi ga iz liste (kucaj dio imena ili prijave)." 'err'; [void]$olUser.Focus(); return $null }
        $f.Kor = [int]$id; $f.KorTxt = (Get-OLogUser ([int]$id)).Name
    }
    $dtx = $olDoc.Text.Trim()
    if ($dtx) {
        $k = ConvertTo-OKey $dtx
        if ($null -eq $k) { Set-Msg $olStatus 'Broj dokumenta nije ispravan – npr. 26-3002-002736 (može i 26-3002-2736 ili 2630020002736).' 'err'; [void]$olDoc.Focus(); return $null }
        $f.Key = $k; $f.View = ConvertTo-OLogView $k
    }
    $itx = $olIdent.Text.Trim()
    if ($itx) {
        if ($itx.Length -gt 16) { Set-Msg $olStatus 'Ident je najviše 16 znakova.' 'err'; [void]$olIdent.Focus(); return $null }
        $f.Ident = $itx
    }
    if ($f.Key -and $f.Ident) { Set-Msg $olStatus 'Traži po dokumentu ili po identu – jedno od dva (za stavke dokumenta dovoljan je dokument).' 'err'; [void]$olIdent.Focus(); return $null }
    # otvaranja i ispisi: granice (Dnevnik dogadjaja nema indeks po korisniku ni dokumentu)
    $end = $(if ($null -ne $f.Do) { $f.Do } else { (Get-Date).Date.AddDays(1) })
    $f.OdEv = $f.Od; $f.DoEv = $f.Do; $f.OdRp = $f.Od; $f.DoRp = $f.Do
    if ($null -ne $f.Kor -or $f.Ident -or $f.Key) {
        $lim = $end.AddDays(-$OLogEvDays)
        if ($null -eq $f.OdEv -or $f.OdEv -lt $lim) {
            $f.OdEv = $lim
            if (-not $f.Key) { [void]$f.Notes.Add("Otvaranja: uz korisnika ili ident traži se najviše $OLogEvDays dan unazad (od $($lim.ToString('dd.MM.yyyy'))) – Dnevnik događaja nema indeks po korisniku") }
        }
    }
    if ($f.Key -and $null -eq $f.OdRp) { $f.OdRp = $end.AddDays(-$OLogRpDays) }
    return $f
}

# ---------- vrste radnji (dugmad sa brojem) i pretraga u ucitanim zapisima ----------
function Get-OLogKindsSaved {
    $s = [string]$state.IniSaved['Operacije/LogoviVrste']
    if (-not $s) { $s = $OLogKindsDefault }
    $on = @{}
    foreach ($k in $OLogKinds) { $on[$k.Key] = $false }
    foreach ($p in ($s -split ',')) { $p = $p.Trim(); if ($on.ContainsKey($p)) { $on[$p] = $true } }
    return $on
}
function Save-OLogKinds {
    $s = (@(foreach ($k in $OLogKinds) { if ($state.OLog.Kinds[$k.Key]) { $k.Key } }) -join ',')
    if (-not $s) { $s = '-' }
    if ([string]$state.IniSaved['Operacije/LogoviVrste'] -cne $s -and (Update-IniFile $IniFile ([ordered]@{ 'Operacije/LogoviVrste' = $s }))) { $state.IniSaved['Operacije/LogoviVrste'] = $s }
}
function New-OLogChip([string]$key, [string]$text, [string]$color, [string]$tip) {
    $btn = New-Object System.Windows.Controls.Primitives.ToggleButton
    $btn.Style = $oWin.FindResource('LogChip')
    $btn.Tag = $key
    $sp = New-Object System.Windows.Controls.StackPanel
    $sp.Orientation = [System.Windows.Controls.Orientation]::Horizontal
    if ($color) {
        $dot = New-Object System.Windows.Shapes.Ellipse
        $dot.Width = 8; $dot.Height = 8; $dot.Margin = New-Object System.Windows.Thickness(0, 1, 7, 0); $dot.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
        $dot.Fill = New-Object System.Windows.Media.SolidColorBrush ([System.Windows.Media.ColorConverter]::ConvertFromString($color))
        [void]$sp.Children.Add($dot)
    }
    $t = New-Object System.Windows.Controls.TextBlock
    $t.Text = $text; $t.VerticalAlignment = [System.Windows.VerticalAlignment]::Center
    $nb = New-Object System.Windows.Controls.TextBlock
    $nb.Margin = New-Object System.Windows.Thickness(7, 0, 0, 0); $nb.VerticalAlignment = [System.Windows.VerticalAlignment]::Center; $nb.FontSize = 12
    $nb.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
    [void]$sp.Children.Add($t); [void]$sp.Children.Add($nb)
    $btn.Content = $sp
    $btn.ToolTip = $tip
    return @{ Btn = $btn; N = $nb }
}
function Initialize-OLogChips {
    $olChips.Children.Clear()
    $state.OLog.Kinds = Get-OLogKindsSaved
    $all = New-OLogChip '*' 'Sve' '' 'Sve vrste radnji (klik: uključi sve; ponovo: samo izmjene, nova i brisanja)'
    $all.Btn.Add_Click({ Set-OLogAllKinds })
    [void]$olChips.Children.Add($all.Btn)
    $state.OLog.ChipAll = $all
    foreach ($k in $OLogKinds) {
        $c = New-OLogChip $k.Key $k.T $k.C ($k.D + '. Klik uključuje / isključuje prikaz.')
        $c.Btn.IsChecked = [bool]$state.OLog.Kinds[$k.Key]
        $c.Btn.Add_Click({ param($s, $e) $state.OLog.Kinds[[string]$s.Tag] = ($s.IsChecked -eq $true); Save-OLogKinds; Update-OLogFilter })
        $state.OLog.Chips[$k.Key] = $c
        [void]$olChips.Children.Add($c.Btn)
    }
    Sync-OLogAllChip
}
function Sync-OLogAllChip {
    $allOn = $true
    foreach ($k in $OLogKinds) { if (-not $state.OLog.Kinds[$k.Key]) { $allOn = $false } }
    if ($null -ne $state.OLog.ChipAll) { $state.OLog.ChipAll.Btn.IsChecked = $allOn }
}
function Set-OLogAllKinds {
    $allOn = $true
    foreach ($k in $OLogKinds) { if (-not $state.OLog.Kinds[$k.Key]) { $allOn = $false } }
    foreach ($k in $OLogKinds) {
        $on = $(if ($allOn) { $k.Key -in @('Izmjena', 'Novo', 'Brisanje') } else { $true })
        $state.OLog.Kinds[$k.Key] = $on
        $state.OLog.Chips[$k.Key].Btn.IsChecked = $on
    }
    Save-OLogKinds
    Update-OLogFilter
}
function Update-OLogFilter {
    Sync-OLogAllChip
    $v = $olGrid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { Update-OLogCount; return }
    $terms = Get-OLogTerms $olSearch.Text
    # broj po vrsti: zapisi koji odgovaraju pretrazi (bez obzira na izabrane vrste)
    $cnt = @{}
    foreach ($k in $OLogKinds) { $cnt[$k.Key] = 0 }
    $map = @{}
    foreach ($k in $OLogKinds) { foreach ($rr in $k.R) { $map[$rr] = $k.Key } }
    foreach ($r in $v.Table.Rows) {
        $ok = $true
        if ($terms.Count -gt 0) { $s = [string]$r['Srch']; foreach ($w in $terms) { if ($s.IndexOf($w, [StringComparison]::Ordinal) -lt 0) { $ok = $false; break } } }
        if ($ok) { $kk = $map[[string]$r['Radnja']]; if ($kk) { $cnt[$kk]++ } }
    }
    foreach ($k in $OLogKinds) { $state.OLog.Chips[$k.Key].N.Text = Format-OLogNum $cnt[$k.Key] 0 }
    $parts = New-Object System.Collections.ArrayList
    $on = @(foreach ($k in $OLogKinds) { if ($state.OLog.Kinds[$k.Key]) { foreach ($rr in $k.R) { "'" + $rr + "'" } } })
    if ($on.Count -eq 0) { [void]$parts.Add('1 = 0') }
    elseif ($on.Count -lt $map.Count) { [void]$parts.Add('Radnja IN (' + ($on -join ', ') + ')') }
    foreach ($w in $terms) { [void]$parts.Add("Srch LIKE '%" + $w + "%'") }
    try { $v.RowFilter = ($parts -join ' AND ') } catch { $v.RowFilter = '' }
    Update-OLogCount
    Update-OEmpty $olGrid
}
function Update-OLogCount {
    $v = $olGrid.ItemsSource
    if ($v -isnot [System.Data.DataView]) { $olCount.Text = ''; return }
    $tot = $v.Table.Rows.Count
    $olCount.Text = $(if ($v.Count -eq $tot) { 'Zapisa: ' + (Format-OLogNum $tot 0) } else { 'Prikazano: ' + (Format-OLogNum $v.Count 0) + ' od ' + (Format-OLogNum $tot 0) }) +
                    '    |    dvoklik ili Enter = detalji (šta je tačno promijenjeno, istorija zapisa)'
}

# ---------- pretraga ----------
function Initialize-OLog {
    if ($state.OLog.Inited) { return }
    $state.OLog.Inited = $true
    Enable-CerComboSearch $olUser
    $conn = Get-OConn $olStatus
    if (-not $conn) { return }
    try { Update-OLogUsers $conn }
    catch { Set-Msg $olStatus ('Spisak korisnika nije učitan: ' + $_.Exception.Message) 'err' }
}
function Update-OLog {
    $conn = Get-OConn $olStatus
    if (-not $conn) { return }
    # imena korisnika (i filter Korisnik) - za ovu bazu
    $key = "$($conn.Server)|$($conn.Database)".ToUpperInvariant()
    if ($state.OLog.UsersKey -ne $key) {
        try { Update-OLogUsers $conn } catch { Set-Msg $olStatus ('Spisak korisnika nije učitan: ' + $_.Exception.Message) 'err'; return }
    }
    $f = Get-OLogFilterInput
    if ($null -eq $f) { return }
    Set-Busy $oWin $true
    try {
        $m = Get-OLogMeta $conn
        $q = New-OLogQuery $m $f
        Set-Msg $olStatus 'Tražim u logovima Pantheona...' 'muted'
        Flush-UI $oWin
        $sw = [System.Diagnostics.Stopwatch]::StartNew()
        Invoke-OSql $conn $q.Sql (Get-OLogParams $f $m) 'table' 300
        $sqlMs = $sw.ElapsedMilliseconds
        $res = Convert-OLogResult $state.ORes $f $q
        $state.OLConn = $conn
        $state.OLog.Res = $res; $state.OLog.Groups = $res.Groups; $state.OLog.Filter = $f; $state.OLog.Query = $q
        $olGrid.ItemsSource = $res.Table.DefaultView
        Update-OLogFilter
        $what = New-Object System.Collections.ArrayList
        [void]$what.Add($(if ($f.Period -eq $ODocPeriodAny) { 'bilo kad' } elseif ($null -ne $f.Do -and $f.Do.AddDays(-1) -eq $f.Od) { $f.Od.ToString('dd.MM.yyyy') } else { $f.Od.ToString('dd.MM.yyyy') + ' – ' + $(if ($null -ne $f.Do) { $f.Do.AddDays(-1).ToString('dd.MM.yyyy') } else { 'danas' }) }))
        if ($f.KorTxt) { [void]$what.Add($f.KorTxt) }
        if ($f.View) { [void]$what.Add('dokument ' + $f.View) }
        if ($f.Ident) { [void]$what.Add('ident ' + $f.Ident) }
        $msg = 'Učitano radnji: ' + (Format-OLogNum $res.Table.Rows.Count 0) + ' (' + ($what -join ', ') + ')    |    trajanje ' + ([double]$sw.ElapsedMilliseconds / 1000).ToString('0.0') + ' s (baza ' + ([double]$sqlMs / 1000).ToString('0.0') + ' s)'
        $all = New-Object System.Collections.ArrayList
        foreach ($x in $f.Notes) { [void]$all.Add($x) }
        if ($f.Key -and $null -ne $res.Range -and $res.Range['OdEv'] -isnot [System.DBNull] -and $res.Range['DoEv'] -isnot [System.DBNull]) {
            [void]$all.Add('otvaranja dokumenta: ' + ([datetime]$res.Range['OdEv']).ToString('dd.MM.yyyy') + ' – ' + ([datetime]$res.Range['DoEv']).AddDays(-1).ToString('dd.MM.yyyy') + ', ispisi do ' + $(if ($res.Range['DoRp'] -isnot [System.DBNull]) { ([datetime]$res.Range['DoRp']).AddDays(-1).ToString('dd.MM.yyyy') } else { 'danas' }))
        }
        foreach ($x in $res.Notes) { [void]$all.Add($x) }
        foreach ($x in $q.Skip) { [void]$all.Add('nije dostupno: ' + $x) }
        if ($all.Count -gt 0) { $msg += "`r`n" + ($all -join '  ·  ') }
        if ($res.Errors.Count -gt 0) { Set-Msg $olStatus ($msg + "`r`n" + ($res.Errors -join '  ·  ')) 'warn' -NoToast }
        else { Set-Msg $olStatus $msg 'text' }
        if ($olGrid.Items.Count -gt 0) { try { $olGrid.SelectedIndex = 0; $olGrid.ScrollIntoView($olGrid.Items[0]) } catch { } }
    }
    catch { Set-Msg $olStatus ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $oWin $false }
}
function Clear-OLogFilters {
    $olCmbPeriod.SelectedItem = (Get-OLogPeriodSaved)
    Set-OLogPeriod
    $olUser.Text = ''; $olUser.SelectedIndex = 0
    $olDoc.Clear(); $olIdent.Clear(); $olSearch.Clear()
}
# brzi filter iz reda (desni klik / detalji): samo korisnik, samo dokument (bilo kad), samo artikal (bilo kad)
function Set-OLogQuick([string]$what, [string]$val, [int]$uid = -1) {
    if ($what -eq 'Kor') {
        $u = Get-OLogUser $uid
        $lbl = $null
        foreach ($kv in $state.OLog.UserByLabel.GetEnumerator()) { if ([int]$kv.Value -eq $uid) { $lbl = $kv.Key; break } }
        $olUser.Text = $(if ($lbl) { $lbl } elseif ($u.Login) { $u.Login } else { '#' + $uid })
        $olDoc.Clear(); $olIdent.Clear()
    } elseif ($what -eq 'Doc') {
        $olDoc.Text = $val; $olIdent.Clear(); $olUser.Text = ''; $olUser.SelectedIndex = 0
        $olCmbPeriod.SelectedItem = $ODocPeriodAny
    } elseif ($what -eq 'Ident') {
        $olIdent.Text = $val; $olDoc.Clear(); $olUser.Text = ''; $olUser.SelectedIndex = 0
        $olCmbPeriod.SelectedItem = $ODocPeriodAny
    }
    $olSearch.Clear()
    Update-OLog
}
function Test-OLogDocRow($item) { return ($item -is [System.Data.DataRowView] -and ([string]$item['Dokument']) -match '^\d{2}-[0-9A-Z]{4}-\d{6,7}$') }
# otvori dokument iz reda: racun (tHE_Move) ili narudzbenica (tHE_Order) - provjera u bazi gdje je
function Open-OLogDoc([string]$view, $owner = $null) {
    $k = ConvertTo-OKey $view
    if ($null -eq $k -or $null -eq $state.OLConn) { return }
    if ($null -eq $owner) { $owner = $oWin }
    try {
        Invoke-OSql $state.OLConn "SET NOCOUNT ON; SELECT CASE WHEN EXISTS (SELECT 1 FROM dbo.tHE_Move WITH (NOLOCK) WHERE acKey = @k) THEN 'D' WHEN EXISTS (SELECT 1 FROM dbo.tHE_Order WITH (NOLOCK) WHERE acKey = @k) THEN 'O' ELSE '' END;" @{ '@k' = (New-OVarchar $k 13) } 'scalar' 30
        $kind = [string]$state.ORes
        if (-not $kind) { Set-Msg $olStatus "Dokument $view više ne postoji u bazi (obrisan)." 'warn'; return }
        Show-ODocument $kind $k $state.OLConn $owner
    } catch { Set-Msg $olStatus ('Greška: ' + $_.Exception.Message) 'err' }
}
function Get-OLogRowText($item) {
    $s = ([datetime]$item['Vrijeme']).ToString('dd.MM.yyyy HH:mm:ss') + ' · ' + [string]$item['Korisnik']
    if ([string]$item['Login']) { $s += ' (' + [string]$item['Login'] + ')' }
    $s += ' · ' + [string]$item['Radnja'] + ' · ' + [string]$item['Opis']
    if ([string]$item['Racunar']) { $s += ' · računar ' + [string]$item['Racunar'] }
    return $s
}
function Invoke-OLogShortcut($e) {
    if ($e.Key -eq 'Return' -and $olGrid.IsKeyboardFocusWithin -and $olGrid.SelectedItem -is [System.Data.DataRowView]) { Show-OLogDetail $olGrid.SelectedItem; return $true }
    if ((Test-CtrlDown) -and $e.Key -eq 'F') { [void]$olSearch.Focus(); $olSearch.SelectAll(); return $true }
    return $false
}

# ---------- tabela ----------
$OLogCols = @(
    @{ Path = 'Vrijeme';  Head = 'Vrijeme';         W = 1.05; Cell = 'CellLeft'; Hdr = 'HdrLeft'; Fmt = 'dd.MM.yyyy HH:mm:ss' },
    @{ Path = 'Korisnik'; Head = 'Korisnik';        W = 1.15; Cell = 'CellLeft'; Hdr = 'HdrLeft' },
    @{ Path = 'Radnja';   Head = 'Radnja';          W = 0.8;  Hdr = 'HdrLeft'; Badge = $true },
    @{ Path = 'Opis';     Head = 'Šta je urađeno';  W = 4.4;  Cell = 'CellLeft'; Hdr = 'HdrLeft'; Tip = $true },
    @{ Path = 'Dokument'; Head = 'Dokument';        W = 1.0;  Cell = 'CellLeft'; Hdr = 'HdrLeft' },
    @{ Path = 'Ident';    Head = 'Ident';           W = 0.7;  Cell = 'CellLeft'; Hdr = 'HdrLeft' },
    @{ Path = 'Racunar';  Head = 'Računar';         W = 0.95; Cell = 'CellLeft'; Hdr = 'HdrLeft' }
)
foreach ($c in $OLogCols) {
    if ($c.Badge) {
        $col = New-Object System.Windows.Controls.DataGridTemplateColumn
        $col.Header = $c.Head
        $col.CellTemplate = $oWin.FindResource('LogBadgeCell')
        $col.HeaderStyle = $oWin.FindResource($c.Hdr)
        $col.Width = New-Object System.Windows.Controls.DataGridLength($c.W, [System.Windows.Controls.DataGridLengthUnitType]::Star)
        $col.MinWidth = 50; $col.SortMemberPath = $c.Path; $col.IsReadOnly = $true
        [void]$ExportExtra.Add([pscustomobject]@{ Col = $col; Path = $c.Path })
        [void]$olGrid.Columns.Add($col)
        continue
    }
    $col = New-TextColumn $c $oWin
    if ($c.Tip) {
        $st = New-Object System.Windows.Style([System.Windows.Controls.TextBlock], $oWin.FindResource('CellLeft'))
        $tb = New-Object System.Windows.Data.Binding('Opis'); $tb.Mode = [System.Windows.Data.BindingMode]::OneWay
        $st.Setters.Add((New-Object System.Windows.Setter([System.Windows.FrameworkElement]::ToolTipProperty, $tb)))
        $col.ElementStyle = $st
    }
    [void]$olGrid.Columns.Add($col)
}
$olGrid.Add_MouseDoubleClick({
    param($s, $e)
    $row = Get-Ancestor $e.OriginalSource ([System.Windows.Controls.DataGridRow])
    if ($null -ne $row -and $row.Item -is [System.Data.DataRowView]) { Show-OLogDetail $row.Item }
})

# ---------- period, kalendar, polja ----------
foreach ($p in $ODocPeriods) { [void]$olCmbPeriod.Items.Add($p) }
$olCmbPeriod.SelectedItem = (Get-OLogPeriodSaved)
Set-OLogPeriod
$olCmbPeriod.Add_SelectionChanged({
    Set-OLogPeriod
    $p = [string]$olCmbPeriod.SelectedItem
    if ($p -and $p -ne $ODocPeriodAny -and [string]$state.IniSaved['Operacije/LogoviPeriod'] -cne $p -and (Update-IniFile $IniFile ([ordered]@{ 'Operacije/LogoviPeriod' = $p }))) { $state.IniSaved['Operacije/LogoviPeriod'] = $p }
    if ($p -eq 'Opciono') { Invoke-Later $oWin { [void]$olFrom.Focus(); $olFrom.SelectAll() } }
})
foreach ($tb in @($olFrom, $olTo)) { $tb.Add_TextChanged({ if ([string]$olCmbPeriod.SelectedItem -eq 'Opciono') { $olPeriodInfo.Text = '' } }) }
foreach ($k in @('FromOL', 'ToOL')) {
    $c = @{ Tb = $oWin.FindName("Txt$k"); Btn = $oWin.FindName("CalBtn$k"); Pop = $oWin.FindName("CalPop$k"); Cal = $oWin.FindName("Cal$k"); Closed = 0 }
    $state.Cal[$k] = $c
    $c.Btn.ToolTip = 'Izaberi datum u kalendaru'
    try {
        [void][System.Globalization.CultureInfo]::GetCultureInfo('sr-Latn-ME')
        $c.Cal.Language = [System.Windows.Markup.XmlLanguage]::GetLanguage('sr-Latn-ME')
    } catch { }
    $c.Btn.Add_Click({ param($s, $e) Open-OCalendar ([string]$s.Tag) })
    $c.Cal.Add_SelectedDatesChanged({ param($s, $e) Set-OCalendarDate ([string]$s.Tag) })
    $c.Pop.Add_Closed({ param($s, $e) $state.Cal[[string]$s.Tag].Closed = [Environment]::TickCount })
    $c.Cal.Add_PreviewMouseUp({
        param($s, $e)
        if ([System.Windows.Input.Mouse]::Captured -is [System.Windows.Controls.Primitives.CalendarItem]) { [void][System.Windows.Input.Mouse]::Capture($null) }
    })
}
$olUser.ToolTip = 'Kucaj dio imena, prezimena ili prijave (npr. EDINAD) i izaberi iz liste. Prazno = svi korisnici.'
$olDoc.ToolTip = 'Broj dokumenta (npr. 26-3002-002736): sve o tom dokumentu - ko ga je kreirao, mijenjao (zaglavlje i stavke), ispisivao, otvarao i obrisao. Uz Bilo kad.'
$olIdent.ToolTip = 'Ident artikla: kreiranje i izmjene artikla, cijene po objektima, stavke dokumenata sa tim artiklom (dodane, izmijenjene, obrisane), otvaranja u šifarniku.'
$olSearch.ToolTip = 'Pretraga u učitanim zapisima (Ctrl+F): korisnik, opis, dokument, ident, računar. Kvačice nisu bitne (c = č = ć). Više riječi = sve moraju postojati. Esc briše.'
$olBtnFind.Add_Click({ Update-OLog })
$olBtnClear.Add_Click({ Clear-OLogFilters })
$olBtnDetail.Add_Click({ if ($olGrid.SelectedItem -is [System.Data.DataRowView]) { Show-OLogDetail $olGrid.SelectedItem } else { Set-Msg $olStatus 'Izaberi red u tabeli.' 'err' } })
$state.OLog.Timer = New-Object System.Windows.Threading.DispatcherTimer
$state.OLog.Timer.Interval = [TimeSpan]::FromMilliseconds(220)
$state.OLog.Timer.Add_Tick({ $state.OLog.Timer.Stop(); Update-OLogFilter })
$olSearch.Add_TextChanged({ $state.OLog.Timer.Stop(); $state.OLog.Timer.Start() })
$olSearch.Add_PreviewKeyDown({
    param($s, $e)
    if ($e.Key -eq 'Escape' -and $olSearch.Text) { $olSearch.Clear(); $e.Handled = $true }
    elseif ($e.Key -eq 'Down' -and $olGrid.Items.Count -gt 0) { $olGrid.SelectedIndex = 0; [void]$olGrid.Focus(); $e.Handled = $true }
})
Initialize-OLogChips

# ---------- desni klik ----------
Register-CerGridCtx $olGrid @{
    Items = @(
        @{ T = 'Detalji...'; K = 'Dvoklik'; Show = { param($c) $c.Item -is [System.Data.DataRowView] }; Run = { param($c) Show-OLogDetail $c.Item } },
        @{ T = 'Otvori dokument'; Show = { param($c) Test-OLogDocRow $c.Item }; Run = { param($c) Open-OLogDoc ([string]$c.Item['Dokument']) } },
        @{ T = 'Otvori artikal'; Show = { param($c) Test-CerCtxCol $c 'Ident' }; Run = { param($c) Show-OArticle ([string]$c.Item['Ident']).Trim() 'D' $state.OLConn $oWin } }, '-',
        @{ T = { param($c) 'Sve radnje korisnika ' + [string]$c.Item['Korisnik'] }; Show = { param($c) $c.Item -is [System.Data.DataRowView] -and [int]$c.Item['KorisnikId'] -ge 0 }
           Run = { param($c) Set-OLogQuick 'Kor' '' ([int]$c.Item['KorisnikId']) }; D = 'isti period, samo ovaj korisnik' },
        @{ T = { param($c) 'Sve o dokumentu ' + [string]$c.Item['Dokument'] }; Show = { param($c) Test-OLogDocRow $c.Item }
           Run = { param($c) Set-OLogQuick 'Doc' ([string]$c.Item['Dokument']) }; D = 'bilo kad: kreiranje, izmjene, ispisi, otvaranja' },
        @{ T = { param($c) 'Sve o artiklu ' + [string]$c.Item['Ident'] }; Show = { param($c) Test-CerCtxCol $c 'Ident' }
           Run = { param($c) Set-OLogQuick 'Ident' ([string]$c.Item['Ident']).Trim() }; D = 'bilo kad' }, '-',
        @{ T = 'Kopiraj opis'; Show = { param($c) $c.Item -is [System.Data.DataRowView] }; Run = { param($c) Set-CerClipboard (Get-OLogRowText $c.Item) 'opis radnje' } }
    )
    ExportBtn = $oBtnExport; MailBtn = $oBtnMail; RefreshBtn = $olBtnFind; RefreshT = 'Ponovi pretragu'
}
