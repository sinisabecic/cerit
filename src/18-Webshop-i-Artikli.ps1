
# ---------- WEBSHOP ----------
function Update-OWebIdsInfo {
    $l = Get-CerIdentList $owIds.Text                    # 3.43.0: samo ispravni ID-evi
    $n = $l.Ids.Count
    $owIdsInfo.Text = $(if ($n -gt 0) { "U spisku: $n ID-eva" } else { '' }) + $(if ($l.Bad.Count -gt 0) { "$(if ($n -gt 0) { ', ' } else { '' })nije ID: $($l.Bad.Count)" } else { '' })
}
function Update-OWebCount { Update-OCount $owGrid $owMaster $owCount 'artikala' '' }

function Update-OWeb {
    $il = Get-CerIdentList $owIds.Text                   # 3.43.0: samo ispravni ID-evi (rijeci, klasifikacije... se zanemaruju)
    $ids = $il.Ids
    if ($ids.Count -eq 0) {
        Set-Msg $owStatus ('Nalijepi bar jedan ID artikla.' + $(if ($il.Bad.Count) { ' U polju nema ispravnih ID-eva (nije ID: ' + (Format-CerShortList $il.Bad 8) + ').' } else { '' })) 'err'
        [void]$owIds.Focus(); return
    }
    $conn = Get-OConn $owStatus
    if (-not $conn) { return }
    $state.OWConn = $conn
    Set-Busy $oWin $true
    Set-Msg $owStatus "Učitavam $($ids.Count) ID-eva..." 'muted'
    Flush-UI $oWin
    try {
        $ip = Split-OPatterns $ids
        Invoke-OSql $conn $sqlOpWebLoad @{ '@ids' = (New-OXmlParam $ip.Exact); '@idpat' = (New-OXmlParam $ip.Pats) }
        $ds = $state.ORes
        [void](Set-OTable $owGrid $ds.Tables[0] 'Ident' $null 0)
        $miss = @($ds.Tables[1].Rows | ForEach-Object { [string]$_['Ident'] })
        if ($miss.Count -gt 0) {
            $owMiss.Text = "Nema u šifarniku artikala ($($miss.Count)): " + ((@($miss | Select-Object -First 40)) -join ', ') + $(if ($miss.Count -gt 40) { ' ...' } else { '' })
        } else { $owMiss.Text = '' }
        Update-OWebCount
        $on = @($ds.Tables[0].Rows | Where-Object { $_['WebKod'] -eq 'T' }).Count
        $from = if ($ip.Pats.Count -gt 0) { "$($ip.Exact.Count) ID-eva i $($ip.Pats.Count) obrazaca sa %" } else { "$($ids.Count) ID-eva" }
        Set-Msg $owStatus ("Pronađeno: $($ds.Tables[0].Rows.Count) artikala (spisak: $from)    |    na webshopu: $on, nije: $($ds.Tables[0].Rows.Count - $on). Svi pronađeni su označeni." +
                           $(if ($il.Bad.Count) { "    |    Zanemareno, nije ID ($($il.Bad.Count)): " + (Format-CerShortList $il.Bad 10) } else { '' })) 'text'
    }
    catch { Set-Msg $owStatus ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $oWin $false }
}

function Invoke-OWebSet([string]$val) {
    if ($null -eq $state.OWConn -or $owGrid.ItemsSource -isnot [System.Data.DataView]) { Set-Msg $owStatus 'Prvo učitaj artikle.' 'err'; return }
    $sel = Get-OChecked $owGrid
    if ($sel.Count -eq 0) { Set-Msg $owStatus 'Nema označenih artikala.' 'err'; return }
    $chg = @($sel | Where-Object { [string]$_['WebKod'] -ne $val })
    $txt = if ($val -eq 'T') { 'NA webshop (T)' } else { 'SA webshopa (F)' }
    if ($chg.Count -eq 0) { Set-Msg $owStatus "Svi označeni artikli već imaju webshop = $val." 'muted'; return }
    $conn = $state.OWConn
    $lines = @($chg | Select-Object -First 14 | ForEach-Object { "$(([string]$_['Ident']).Trim())   $(([string]$_['Naziv']).Trim())" })
    $msg = "Prebaciti $($chg.Count) artikala $txt $(Get-OWhere $conn)?`r`n`r`n" + (Format-OList $lines 14 $chg.Count)
    if ($sel.Count -gt $chg.Count) { $msg += "`r`n`r`n($($sel.Count - $chg.Count) označenih već ima tu vrijednost i preskače se.)" }
    $yes = if ($val -eq 'T') { 'Uključi na webshop' } else { 'Isključi sa webshopa' }
    if (-not (Show-Confirm $oWin 'Webshop' $msg $yes $false)) { return }
    $ids = @($chg | ForEach-Object { ([string]$_['Ident']).Trim() })
    Set-Busy $oWin $true
    try {
        Invoke-OSql $conn $sqlOpArtSet.Replace('__COL__', 'acWebShopItem') @{ '@ids' = (New-OXmlParam $ids); '@val' = (New-OVarchar $val 1) } 'scalar'
        $n = [int]$state.ORes
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Webshop -> $val, izmijenjeno $n od $($ids.Count): " + ((@($ids | Select-Object -First 200)) -join ', ') + $(if ($ids.Count -gt 200) { ' ...' } else { '' }))
        Set-Busy $oWin $false
        Update-OWeb
        Set-Msg $owStatus "Webshop = $val upisano za $n artikala." 'ok'
    }
    catch {
        Write-AuditLog "OPER    [$($conn.Server) / $($conn.Database)]  Webshop -> $val NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $owStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $oWin $false }
}

# ---------- ARTIKLI ----------
function Update-OArtCount { Update-OCount $oaGrid $oaMaster $oaCount 'artikala' $state.OAExtra }

# 3.43.1: potpis pretrage (svi filteri, objekti za zalihu, ucitane velike kolone) - ista pretraga se ne pokrece dva puta
$state.OASeq = 0; $state.OARun = $false; $state.OASig = ''; $state.OALaterSeq = -1
function Get-OArtSig {
    $p = New-Object System.Collections.ArrayList
    foreach ($x in @($oaIds.Text, $oaSearch.Text, $oaClass.Text, $oaProd.Text, $oaBrand.Text, $oaCmbWeb.SelectedIndex, $oaCmbAct.SelectedIndex,
                     $oaCmbStock.SelectedIndex, $oaCmbLock.SelectedIndex, (Get-OArtWhKey), (@($StockWarehouses) -join ','))) { [void]$p.Add([string]$x) }
    foreach ($c in $ArtCols) { if ($c.Big -and $state.OACols[$c.Path].Visibility -eq [System.Windows.Visibility]::Visible) { [void]$p.Add($c.Path) } }
    if ($null -ne $state.OAAttr) { foreach ($x in (Get-OArtAttrShown)) { [void]$p.Add("Atr_$($x.Q)") } }       # 3.64.0: kolone atributa
    return ($p -join [string][char]1)
}
# ponovna pretraga poslije zatvaranja izbora (Zaliha iz objekata, kolone): preskace se ako je u medjuvremenu vec pretrazeno
# (npr. klik na Trazi kojim je izbor zatvoren)
function Request-OArtRefresh {
    $state.OALaterSeq = [int]$state.OASeq
    Invoke-Later $oWin { if ([int]$state.OASeq -eq [int]$state.OALaterSeq) { Update-OArt } }
}
function Update-OArt {
    # upit vec traje (zatvaranje izbora objekata + klik na Trazi, dvoklik na Trazi...): ista pretraga se preskace, a izmijenjena
    # (ili ako traje neki drugi upit) se pokrene cim tekuci upit zavrsi - umjesto greske "Prethodni upit jos traje"
    if ($state.OSqlUserRun) {
        if (-not $state.OARun -or (Get-OArtSig) -ne $state.OASig) { Add-OSqlAfter 'OArt' { Update-OArt } }
        return
    }
    $conn = Get-OConn $oaStatus
    if (-not $conn) { return }
    $il  = Get-CerIdentList $oaIds.Text                 # 3.43.0: samo ispravni ID-evi (rijeci, klasifikacije, '1 artikal'... se zanemaruju)
    $ids = $il.Ids
    if ($ids.Count -eq 0 -and $il.Bad.Count -gt 0) {     # samo neispravno u polju: bez ovoga bi se trazili SVI artikli
        Set-Msg $oaStatus ('U polju Samo ovi ID-evi nema ispravnih ID-eva (nije ID: ' + (Format-CerShortList $il.Bad 8) + '). Ispravi ili isprazni polje.') 'err'
        [void]$oaIds.Focus(); return
    }
    $ip  = Split-OPatterns $ids
    $q  = ConvertTo-OLike $oaSearch.Text
    # klasifikacije odvojene zarezom: bez % = tacna klasifikacija, sa % = obrazac (npr. P08-01-%)
    $cls = @($oaClass.Text -split '[,;\r\n]+' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    $clp = Split-OPatterns $cls
    $pr = ConvertTo-OLike $oaProd.Text
    $bn = ConvertTo-OLike $oaBrand.Text
    # velika tekstualna polja samo ako su te kolone prikazane
    $extra = ''
    foreach ($c in $ArtCols) {
        if ($c.Big -and $state.OACols[$c.Path].Visibility -eq [System.Windows.Visibility]::Visible) { $extra += ",`n    $($c.Sql) AS $($c.Path)" }
    }
    $state.OAConn = $conn
    $sw = Get-OArtStockWh                                # Zaliha iz objekata (3.41.0)
    $keep = Get-OKeep $oaGrid 'Ident'
    $state.OASeq = [int]$state.OASeq + 1
    $state.OASig = Get-OArtSig
    $state.OARun = $true
    Set-Busy $oWin $true
    Set-Msg $oaStatus 'Tražim artikle...' 'muted'
    Flush-UI $oWin
    try {
        $prm = @{
            '@q'    = (New-OVarchar $q 200)
            '@ncl'  = [int]$cls.Count
            '@cle'  = (New-OXmlParam $clp.Exact)
            '@clp'  = (New-OXmlParam $clp.Pats)
            '@pr'   = (New-OVarchar $pr 260)
            '@br'   = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 260; Value = $bn }
            '@skl'  = (New-OXmlParam $StockWarehouses)
            '@sklz' = (New-OXmlParam $sw.List)
            '@zsve' = [int]$sw.All
            '@web'  = [int]$oaCmbWeb.SelectedIndex
            '@akt'  = [int]$oaCmbAct.SelectedIndex
            '@zal'  = [int]$oaCmbStock.SelectedIndex
            '@zak'  = [int]$oaCmbLock.SelectedIndex
            '@nids' = [int]$ids.Count
            '@ids'  = (New-OXmlParam $ip.Exact)
            '@idpat' = (New-OXmlParam $ip.Pats)
        }
        Invoke-OSql $conn $sqlOpArtFind.Replace('__EXTRA__', $extra) $prm 'table' 300
        $dt = $state.ORes.Tables[0]
        $attrErr = Add-OArtAttrValues $conn $dt                       # 3.64.0: kolone atributa (vrijednosti za artikle iz tabele)
        if ($state.OAOpsKey -ne "$($conn.Server)/$($conn.Database)") { Initialize-OArtAttrs; Update-OArtAttrOps }   # 3.65.0: izmjena atributa
        Reset-APicFail                                   # slike koje ranije nisu ucitane: pokusaj ponovo (19-Slike.ps1)
        [void](Set-OTable $oaGrid $dt 'Ident' $keep 0)
        $state.OAExtra = ''
        Update-OArtCount
        $msg = "Pronađeno: $($dt.Rows.Count)"
        if ($ids.Count -gt 0) {
            $found = @{}; foreach ($r in $dt.Rows) { $found[([string]$r['Ident']).Trim().ToUpperInvariant()] = $true }
            $miss = @($ip.Exact | Where-Object { -not $found.ContainsKey($_.ToUpperInvariant()) })
            if ($miss.Count -gt 0) { $msg += "    |    ID-evi koji nisu pronađeni ($($miss.Count)): " + ((@($miss | Select-Object -First 30)) -join ', ') }
            if ($il.Bad.Count -gt 0) { $msg += "    |    Zanemareno, nije ID ($($il.Bad.Count)): " + (Format-CerShortList $il.Bad 10) }
        }
        if ($attrErr) { $msg += "    |    Atributi: $attrErr" }
        Set-Msg $oaStatus $msg 'text'
    }
    catch { Set-Msg $oaStatus ('Greška: ' + $_.Exception.Message) 'err' }
    finally { $state.OARun = $false; Set-Busy $oWin $false }
}

# Spisak postojecih brendova (atribut Brend) za padajucu listu; ucitava se jednom po konekciji
# 3.49.0: lista vrijednosti desnog padajuceg menija (Brend, Proizvodjac, Primarni dobavljac) - iz baze, jednom po vrsti;
# $state.OAListMap: tekst u meniju -> vrijednost (dobavljac: "SIFRA  ·  Naziv" -> SIFRA)
# izmjena po indeksu u meniju (staticke + atributi iz baze, 3.65.0); $null = nista / naslov sekcije
function Get-OArtOp([int]$i) {
    if ($i -lt 0 -or $null -eq $state.OAOps -or $i -ge $state.OAOps.Count) { return $null }
    $op = $state.OAOps[$i]
    if ($op.Type -eq 'sep') { return $null }
    return $op
}
function Get-OArtListKind {
    $op = Get-OArtOp $oaCmbOp.SelectedIndex
    if ($null -eq $op) { return '' }
    if ($op.Type -eq 'attr') { return "atr:$($op.Q)" }
    if ($op.Type -eq 'brand') { return 'brend' }
    if ($op.Type -eq 'list') { return [string]$op.List }
    return ''
}
function Update-OArtListVals([switch]$Force) {
    $cmb = $oWin.FindName('CmbBrandOA')
    $kind = Get-OArtListKind
    if (-not $kind) { return }
    if ($cmb.Items.Count -gt 0 -and $state.OAListKind -eq $kind -and -not $Force) { return }
    $conn = $state.OAConn
    if ($null -eq $conn) { $conn = Get-OConn $oaStatus }
    if ($null -eq $conn) { return }
    try {
        $q = $(if ($kind -like 'atr:*') { [int]$kind.Substring(4) } else { 0 })
        Invoke-OSql $conn $sqlOpArtListVals @{ '@kind' = (New-OVarchar ($kind -replace ':.*$', '') 10); '@q' = $q } 'table' 60
        $keep = $cmb.Text
        if ($cmb.Tag -is [hashtable]) { $cmb.Tag.Busy = $true }
        try {
            $cmb.Items.Filter = $null
            $cmb.Items.Clear()
            $map = @{}
            foreach ($r in $state.ORes.Tables[0].Rows) {
                $t = [string]$r['T']
                if (-not $map.ContainsKey($t)) { $map[$t] = ([string]$r['V']).Trim(); [void]$cmb.Items.Add($t) }
            }
            $state.OAListMap = $map; $state.OAListKind = $kind
            $cmb.Text = $keep
        } finally { if ($cmb.Tag -is [hashtable]) { $cmb.Tag.Busy = $false } }
    } catch { Set-Msg $oaStatus ('Lista vrijednosti se ne može učitati: ' + $_.Exception.Message) 'err' }
}

function Update-OArtOpUi {
    $i = $oaCmbOp.SelectedIndex
    $oaCmbVal.Items.Clear()
    $cmbList = $oWin.FindName('CmbBrandOA')
    Show-Visible $cmbList $false
    $op = Get-OArtOp $i
    if ($null -eq $op) { Show-Visible $oaTxtVal $false; Show-Visible $oaCmbVal $true; return }
    if ($op.Type -eq 'brand' -or $op.Type -eq 'list' -or $op.Type -eq 'attr') {
        Show-Visible $oaCmbVal $false; Show-Visible $oaTxtVal $false; Show-Visible $cmbList $true
        $kind = Get-OArtListKind
        if ($state.OAListKind -ne $kind) {                                     # druga lista: prazno polje i nova lista
            if ($cmbList.Tag -is [hashtable]) { $cmbList.Tag.Busy = $true }
            try { $cmbList.Items.Filter = $null; $cmbList.Items.Clear(); $cmbList.Text = '' } finally { if ($cmbList.Tag -is [hashtable]) { $cmbList.Tag.Busy = $false } }
            $state.OAListKind = ''
        }
        $cmbList.ToolTip = $(if ($op.Type -eq 'attr') { "Atribut $($op.Naziv): kucaj za pretragu, izaberi vrijednost koja se već koristi ili upiši bilo koju novu. Prazno = vrijednost postaje prazna." } else { switch ($kind) {
            'brend'  { 'Brend: kucaj za pretragu, izaberi postojeći ili upiši novi. Prazno = ukloni brend označenim artiklima.' }
            'proizv' { 'Proizvođač (polje po želji SA): kucaj za pretragu, izaberi postojeći ili upiši novi. Prazno = ukloni proizvođača.' }
            'dob'    { 'Primarni dobavljač (subjekat): kucaj šifru ili naziv za pretragu i izaberi. Prazno = bez dobavljača.' }
        } })
        Invoke-Later $oWin { Enable-CerComboSearch $oWin.FindName('CmbBrandOA'); Update-OArtListVals }
        return
    }
    if ($op.Type -eq 'text') {
        Show-Visible $oaCmbVal $false; Show-Visible $oaTxtVal $true
        $oaTxtVal.ToolTip = 'Nova klasifikacija (acClassif), npr. P06-01-04'
    } else {
        Show-Visible $oaTxtVal $false; Show-Visible $oaCmbVal $true
        foreach ($v in $op.Vals) { [void]$oaCmbVal.Items.Add($v.T) }
        $oaCmbVal.SelectedIndex = 0
    }
}

function Invoke-OArtApply {
    if ($null -eq $state.OAConn -or $oaGrid.ItemsSource -isnot [System.Data.DataView]) { Set-Msg $oaStatus 'Prvo pretraži artikle.' 'err'; return }
    $op = Get-OArtOp $oaCmbOp.SelectedIndex
    if ($null -eq $op) { Set-Msg $oaStatus 'Izaberi izmjenu.' 'err'; return }
    $sel = Get-OChecked $oaGrid
    if ($sel.Count -eq 0) { Set-Msg $oaStatus 'Označi bar jedan artikal (klik na red, Ctrl+klik, Ctrl+A = svi).' 'err'; return }

    if ($op.Type -eq 'brand') {
        $val = $oWin.FindName('CmbBrandOA').Text.Trim()
        if ($val.Length -gt 200) { Set-Msg $oaStatus 'Brend može imati najviše 200 znakova.' 'err'; return }
        $valText = $(if ($val) { $val } else { 'ukloni (prazno)' })
    } elseif ($op.Type -eq 'list') {                                           # 3.49.0: Proizvodjac, Primarni dobavljac
        $txt = $oWin.FindName('CmbBrandOA').Text.Trim()
        $val = $(if ($null -ne $state.OAListMap -and $state.OAListKind -eq $op.List -and $state.OAListMap.ContainsKey($txt)) { [string]$state.OAListMap[$txt] }
                 elseif ($op.List -eq 'dob' -and $txt -match '^(.+?)\s+·\s+') { $Matches[1].Trim() } else { $txt })
        if ($val.Length -gt [int]$op.Max) { Set-Msg $oaStatus "$($op.Name) može imati najviše $($op.Max) znakova." 'err'; return }
        $valText = $(if ($val) { $txt } elseif ($op.List -eq 'dob') { 'bez dobavljača (prazno)' } else { 'ukloni (prazno)' })
    } elseif ($op.Type -eq 'attr') {                                           # 3.65.0: bilo koji atribut, vrijednost po izboru
        $val = $oWin.FindName('CmbBrandOA').Text.Trim()
        if ($val.Length -gt 200) { Set-Msg $oaStatus "Vrijednost atributa može imati najviše 200 znakova." 'err'; return }
        $valText = $(if ($val) { $val } else { 'prazno (ukloni vrijednost)' })
    } elseif ($op.Type -eq 'text') {
        $val = $oaTxtVal.Text.Trim()
        if (-not $val) { Set-Msg $oaStatus 'Upiši novu klasifikaciju.' 'err'; [void]$oaTxtVal.Focus(); return }
        if ($val.Length -gt 16) { Set-Msg $oaStatus 'Klasifikacija može imati najviše 16 znakova.' 'err'; return }
        $valText = $val
    } else {
        if ($oaCmbVal.SelectedIndex -lt 0) { Set-Msg $oaStatus 'Izaberi vrijednost.' 'err'; return }
        $v = $op.Vals[$oaCmbVal.SelectedIndex]
        $val = $v.V
        $valText = $v.T
    }
    Invoke-OArtApplyOp $op $val $valText $sel
}
# Desni klik (3.43.0): Deaktiviraj / Ukloni sa Webshopa za oznacene artikle - ista potvrda, upis i audit kao dugme Primijeni
function Invoke-OArtQuickOff([string]$opName) {
    if ($null -eq $state.OAConn -or $oaGrid.ItemsSource -isnot [System.Data.DataView]) { Set-Msg $oaStatus 'Prvo pretraži artikle.' 'err'; return }
    $op = $null
    foreach ($o in $ArtOps) { if ($o.Name -eq $opName) { $op = $o; break } }
    if ($null -eq $op) { return }
    $v = $null
    foreach ($x in $op.Vals) { if ([string]$x.V -eq 'F') { $v = $x; break } }
    $sel = Get-OChecked $oaGrid
    if ($sel.Count -eq 0) { Set-Msg $oaStatus 'Označi bar jedan artikal (klik na red, Ctrl+klik, Ctrl+A = svi).' 'err'; return }
    Invoke-OArtApplyOp $op $v.V $v.T $sel $(if ($opName -eq 'Webshop') { 'Ukloni sa Webshopa' } else { 'Deaktiviraj' })
}
# potvrda, upis, audit log i ponovna pretraga za izabranu izmjenu ($op iz $ArtOps) nad oznacenim artiklima
function Invoke-OArtApplyOp($op, $val, [string]$valText, $sel, [string]$yes = 'Primijeni') {
    $conn = $state.OAConn
    $ids = @($sel | ForEach-Object { ([string]$_['Ident']).Trim() })

    $lines = @($sel | Select-Object -First 14 | ForEach-Object { "$(([string]$_['Ident']).Trim())   $(([string]$_['Naziv']).Trim())" })
    $msg = "$($op.Name) -> $valText za $($sel.Count) označenih artikala $(Get-OWhere $conn)?`r`n`r`n" + (Format-OList $lines 14 $sel.Count) +
           "`r`n`r`nArtikli koji već imaju ovu vrijednost se preskaču."
    if ($op.Type -eq 'outlet' -and $val) { $msg += " Artiklima bez atributa $($op.Col) atribut se dodaje (vrijednost $val)." }
    if ($op.Type -eq 'brand') {
        $msg += $(if ($val) { ' Artiklima bez atributa Brend atribut se dodaje.' } else { ' Brend se briše (vrijednost atributa postaje prazna).' })
        if ($val -and $null -ne $state.OAListMap -and $state.OAListKind -eq 'brend' -and $state.OAListMap.Count -gt 0 -and -not $state.OAListMap.ContainsKey($val)) {
            $msg += "`r`n`r`nPAŽNJA: brend '$val' do sada nije korišćen. Provjeri da li je ispravno upisan."
        }
    }
    if ($op.Type -eq 'list' -and $op.List -eq 'proizv' -and $val -and $null -ne $state.OAListMap -and $state.OAListKind -eq 'proizv' -and $state.OAListMap.Count -gt 0 -and
        -not $state.OAListMap.ContainsKey($val)) {
        $msg += "`r`n`r`nPAŽNJA: proizvođač '$val' do sada nije korišćen. Provjeri da li je ispravno upisan."
    }
    if ($op.Type -eq 'list' -and $op.List -eq 'dob') { $msg += ' Dobavljačeva šifra artikla se ne mijenja.' }
    if ($op.Type -eq 'attr') {
        $msg += $(if ($val) { " Artiklima bez atributa $($op.Naziv) atribut se dodaje." } else { " Vrijednost atributa $($op.Naziv) postaje prazna (atribut ostaje)." })
        if ($val -and $null -ne $state.OAListMap -and $state.OAListKind -eq "atr:$($op.Q)" -and $state.OAListMap.Count -gt 0 -and -not $state.OAListMap.ContainsKey($val)) {
            $msg += "`r`n`r`nPAŽNJA: vrijednost '$val' se do sada nije koristila za atribut $($op.Naziv). Provjeri da li je ispravno upisana."
        }
    }
    if ($op.Type -eq 'text') {
        # klasifikacija koju nema nijedan artikal je vjerovatno greska u kucanju
        try {
            Invoke-OSql $conn 'SELECT COUNT(*) FROM dbo.tHE_SetItem WHERE acClassif = @cl' @{ '@cl' = (New-OVarchar $val 16) } 'scalar' 30
            if ([int]$state.ORes -eq 0) { $msg += "`r`n`r`nPAŽNJA: nijedan artikal sada nema klasifikaciju '$val'. Provjeri da li je ispravno upisana." }
        } catch { }
    }
    if (-not (Show-Confirm $oWin "Artikli - $($op.Name)" $msg $yes ($op.Type -eq 'text')) ) { return }

    Set-Busy $oWin $true
    try {
        if ($op.Type -eq 'brand') {
            Invoke-OSql $conn $sqlOpArtBrand @{ '@ids' = (New-OXmlParam $ids); '@val' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 200; Value = [string]$val } } 'scalar'
        } elseif ($op.Type -eq 'attr') {
            Invoke-OSql $conn $sqlOpArtAttrSet @{ '@ids' = (New-OXmlParam $ids); '@att' = [int]$op.Q; '@val' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 200; Value = [string]$val } } 'scalar'
        } elseif ($op.Type -eq 'list' -and $op.List -eq 'dob') {
            Invoke-OSql $conn $sqlOpArtSetSupplier @{ '@ids' = (New-OXmlParam $ids); '@val' = (New-OVarchar $val 30) } 'scalar'
        } elseif ($op.Type -eq 'list') {
            Invoke-OSql $conn $sqlOpArtSetText.Replace('__COL__', $op.Col) @{ '@ids' = (New-OXmlParam $ids); '@val' = (New-OVarchar $val 255) } 'scalar'
        } elseif ($op.Type -eq 'outlet') {
            Invoke-OSql $conn $sqlOpArtOutlet @{ '@ids' = (New-OXmlParam $ids); '@val' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 10; Value = [string]$val }
                                                 '@attName' = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 100; Value = [string]$op.Col } } 'scalar'      # Outlet / Akcija (3.62.0)
        } elseif ($op.Type -eq 'decimal') {
            Invoke-OSql $conn $sqlOpArtSet.Replace('__COL__', $op.Col) @{ '@ids' = (New-OXmlParam $ids); '@val' = @{ Type = [System.Data.SqlDbType]::Decimal; Value = [decimal]$val } } 'scalar'
        } else {
            $size = if ($op.Type -eq 'char') { 1 } else { 16 }
            Invoke-OSql $conn $sqlOpArtSet.Replace('__COL__', $op.Col) @{ '@ids' = (New-OXmlParam $ids); '@val' = (New-OVarchar $val $size) } 'scalar'
        }
        $n = [int]$state.ORes
        if ($n -lt 0 -and $op.Type -eq 'list') { Set-Msg $oaStatus "Dobavljač '$val' ne postoji u šifarniku subjekata - ništa nije izmijenjeno." 'err'; return }
        if ($n -lt 0) { Set-Msg $oaStatus "U šifarniku atributa (_atributi_sifarnik) nema atributa $($op.Col) - ništa nije izmijenjeno." 'err'; return }
        if ($op.Type -eq 'brand' -or $op.Type -eq 'list' -or $op.Type -eq 'attr') { $state.OAListKind = '' }     # lista se ucita ponovo (nova vrijednost)
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Artikli: $($op.Name) -> $valText, izmijenjeno $n od $($ids.Count): " + ((@($ids | Select-Object -First 200)) -join ', ') + $(if ($ids.Count -gt 200) { ' ...' } else { '' }))
        Set-Busy $oWin $false
        Update-OArt
        Set-Msg $oaStatus "$($op.Name) -> $valText upisano za $n artikala." 'ok'
    }
    catch {
        Write-AuditLog "OPER    [$($conn.Server) / $($conn.Database)]  Artikli: $($op.Name) -> $valText NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $oaStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $oWin $false }
}

# ---------- Artikli: izbor kolona ----------
function Set-OArtColumnVisibility {
    foreach ($r in $state.OAColsTable.Rows) {
        $col = $state.OACols[[string]$r['Key']]
        if ($null -eq $col) { continue }
        $col.Visibility = if ([bool]$r['Prikazi']) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    }
    Update-APicRows $oaGrid                              # ukljucena kolona Slika: slicice za redove na ekranu (19-Slike.ps1)
}
function Save-OArtColumns {
    $keys = @($state.OAColsTable.Rows | Where-Object { [bool]$_['Prikazi'] -and [string]$_['Key'] -ne 'SlikaB' } | ForEach-Object { [string]$_['Key'] })
    $val = $keys -join ', '
    if ([string]$state.IniSaved['Operacije/ArtikliKolone'] -cne $val) {
        if (Update-IniFile $IniFile ([ordered]@{ 'Operacije/ArtikliKolone' = $val })) { $state.IniSaved['Operacije/ArtikliKolone'] = $val }
    }
    # slika artikla (3.37.0): pamti se posebno, da je stari zapis kolona (bez slike) ne sakrije
    $pic = $(if ($state.OACols['SlikaB'].Visibility -eq [System.Windows.Visibility]::Visible) { '1' } else { '0' })
    if ([string]$state.IniSaved['Operacije/ArtikliSlika'] -cne $pic) {
        if (Update-IniFile $IniFile ([ordered]@{ 'Operacije/ArtikliSlika' = $pic })) { $state.IniSaved['Operacije/ArtikliSlika'] = $pic }
    }
}
function Set-OArtColumnsPreset([bool]$all) {
    $state.OAColsBulk = $true
    try {
        foreach ($r in $state.OAColsTable.Rows) {
            $def = $ArtCols | Where-Object { $_.Path -eq [string]$r['Key'] } | Select-Object -First 1
            $r['Prikazi'] = [bool]($all -or $def.Base)
        }
    } finally { $state.OAColsBulk = $false }
    Set-OArtColumnVisibility
}
$state.OAColsTable.add_ColumnChanged({ if (-not $state.OAColsBulk) { Set-OArtColumnVisibility } })
$oaColsList.ItemsSource = $state.OAColsTable.DefaultView
$oaBtnCols.ToolTip = 'Izbor kolona u tabeli Artikli (izbor se pamti).'
$oaBtnCols.Add_Click({
    if (([Environment]::TickCount - [int]$state.OAColsClosed) -lt 300) { return }    # klik koji je upravo zatvorio listu
    $oaPopCols.IsOpen = $true
})
$oaColsBase.Add_Click({ Set-OArtColumnsPreset $false })
$oaColsAll.Add_Click({ Set-OArtColumnsPreset $true })
$oaPopCols.Add_Closed({
    $state.OAColsClosed = [Environment]::TickCount
    Save-OArtColumns
    Save-OArtAttrs                                                       # 3.64.0
    # izabran atribut cije vrijednosti jos nisu ucitane -> ponovi pretragu
    $v0 = $oaGrid.ItemsSource
    if ($v0 -is [System.Data.DataView]) {
        foreach ($x in (Get-OArtAttrShown)) { if (-not $v0.Table.Columns.Contains("Atr_$($x.Q)")) { Request-OArtRefresh; break } }
    }
    # ukljucena velika tekstualna kolona koja jos nije ucitana -> ponovi pretragu
    $v = $oaGrid.ItemsSource
    if ($v -is [System.Data.DataView]) {
        foreach ($c in $ArtCols) {
            if ($c.Big -and $state.OACols[$c.Path].Visibility -eq [System.Windows.Visibility]::Visible -and -not $v.Table.Columns.Contains($c.Path)) {
                Request-OArtRefresh
                break
            }
        }
    }
})
# ---------- Artikli - kolone atributa (3.64.0) ----------
# U izboru kolona sekcija Atributi: svi atributi koji se koriste za artikle (_atributi_sifarnik sa bar jednim redom u
# _atributi_identi). Svaki izabrani atribut je kolona tabele (Atr_<anQid>) sa vrijednoscu atributa artikla; vrijednosti se citaju
# poslije pretrage, samo za artikle iz tabele (sql\OpArtAttrVals.sql). Izbor se pamti po nazivu atributa ([Operacije] ArtikliAtributi).
$state.OAAttr = @{ Table = $null; Cols = @{}; ConnKey = ''; Bulk = $false; Open = $false }
$oaAttrHead = $oWin.FindName('AttrHeadOA'); $oaAttrPanel = $oWin.FindName('AttrPanelOA'); $oaAttrList = $oWin.FindName('AttrListOA')
$oaAttrFind = $oWin.FindName('AttrFindOA'); $oaAttrNone = $oWin.FindName('AttrNoneOA'); $oaAttrInfo = $oWin.FindName('AttrInfoOA')
$oaAttrCount = $oWin.FindName('AttrCountOA'); $oaAttrChev = $oWin.FindName('AttrChevOA')
function Get-OArtAttrSaved {
    $set = New-Object 'System.Collections.Generic.HashSet[string]' ([StringComparer]::OrdinalIgnoreCase)
    foreach ($x in (([string]$state.IniSaved['Operacije/ArtikliAtributi']) -split ',')) { if ($x.Trim()) { [void]$set.Add($x.Trim()) } }
    return , $set
}
# spisak atributa iz baze (jednom po konekciji); $null = nije ucitan
function Initialize-OArtAttrs([switch]$Force) {
    $a = $state.OAAttr
    $conn = $state.OAConn
    if ($null -eq $conn) { $oaAttrInfo.Text = 'Prvo pretraži artikle (Traži) - spisak atributa se čita iz baze.'; return }
    $key = "$($conn.Server)/$($conn.Database)"
    if ($null -ne $a.Table -and $a.ConnKey -eq $key -and -not $Force) { return }
    try { Invoke-OSql $conn $sqlOpArtAttrList @{} 'table' 60 } catch { $oaAttrInfo.Text = 'Atributi se ne mogu učitati: ' + $_.Exception.Message; return }
    $saved = Get-OArtAttrSaved
    $t = New-Object System.Data.DataTable
    [void]$t.Columns.Add('Prikazi', [bool]); [void]$t.Columns.Add('Q', [int]); [void]$t.Columns.Add('Naziv', [string]); [void]$t.Columns.Add('Label', [string])
    $cul = [Globalization.CultureInfo]::GetCultureInfo('de-DE')
    foreach ($r in $state.ORes.Tables[0].Rows) {
        $n = ([string]$r['Naziv']).Trim()
        if (-not $n) { continue }
        [void]$t.Rows.Add($saved.Contains($n), [int]$r['Q'], $n, ("$n  ($(([int]$r['Artikala']).ToString('N0', $cul)))"))
    }
    $a.Table = $t; $a.ConnKey = $key
    $t.add_ColumnChanged({ if (-not $state.OAAttr.Bulk) { Set-OArtAttrVisibility } })
    $oaAttrList.ItemsSource = $t.DefaultView
    $oaAttrFind.Text = ''
    Set-OArtAttrVisibility
    Update-OArtAttrOps
}
# 3.65.0: Izmjena - svi atributi artikala iz baze (ispod naslova Atributi), vrijednost po izboru. Brend, Outlet i Akcija ostaju sa
# svojim izmjenama gore (Brend: acType 1; Outlet / Akcija: dozvoljene vrijednosti).
$OArtAttrOwnOps = @('Brend', 'Outlet', 'Akcija')
function Update-OArtAttrOps {
    $a = $state.OAAttr
    if ($null -eq $a.Table -or $state.OAOpsKey -eq $a.ConnKey) { return }
    $cur = Get-OArtOp $oaCmbOp.SelectedIndex
    $curName = $(if ($null -ne $cur) { [string]$cur.Name } else { '' })
    while ($state.OAOps.Count -gt $ArtOps.Count) { $state.OAOps.RemoveAt($state.OAOps.Count - 1); $oaCmbOp.Items.RemoveAt($oaCmbOp.Items.Count - 1) }
    $list = @($a.Table.Rows | Where-Object { $OArtAttrOwnOps -notcontains ([string]$_['Naziv']) })
    if ($list.Count -gt 0) {
        $hd = New-Object System.Windows.Controls.ComboBoxItem
        $hd.Content = 'Atributi (svi iz baze)'; $hd.IsEnabled = $false; $hd.FontSize = 11; $hd.FontWeight = 'SemiBold'
        $hd.Margin = New-Object System.Windows.Thickness(0, 6, 0, 0)
        [void]$oaCmbOp.Items.Add($hd); [void]$state.OAOps.Add(@{ Name = ''; Type = 'sep' })
        foreach ($r in $list) {
            $n = [string]$r['Naziv']
            [void]$state.OAOps.Add(@{ Name = "$n (atribut)"; Naziv = $n; Q = [int]$r['Q']; Col = $n; Type = 'attr'; Vals = @() })
            [void]$oaCmbOp.Items.Add("$n (atribut)")
        }
    }
    $state.OAOpsKey = $a.ConnKey
    if ($curName) { for ($i = 0; $i -lt $state.OAOps.Count; $i++) { if ([string]$state.OAOps[$i].Name -eq $curName) { $oaCmbOp.SelectedIndex = $i; break } } }
}
$oaCmbOp.Add_DropDownOpened({ if ($null -ne $state.OAConn) { Initialize-OArtAttrs; Update-OArtAttrOps } })
# kolona atributa (pravi se prvi put kad se izabere)
function Get-OArtAttrCol([int]$q, [string]$name) {
    $a = $state.OAAttr
    if ($a.Cols.ContainsKey($q)) { return $a.Cols[$q] }
    $col = New-TextColumn @{ Path = "Atr_$q"; Head = $name; W = 0.9; Cell = 'CellLeft'; Hdr = 'HdrLeft' } $oWin
    $col.Visibility = [System.Windows.Visibility]::Collapsed
    [void]$oaGrid.Columns.Add($col)
    $a.Cols[$q] = $col
    return $col
}
function Set-OArtAttrVisibility {
    $a = $state.OAAttr
    if ($null -eq $a.Table) { return }
    $n = 0
    foreach ($r in $a.Table.Rows) {
        $q = [int]$r['Q']
        if ([bool]$r['Prikazi']) { $c = Get-OArtAttrCol $q ([string]$r['Naziv']); $c.Header = [string]$r['Naziv']; $c.Visibility = [System.Windows.Visibility]::Visible; $n++ }
        elseif ($a.Cols.ContainsKey($q)) { $a.Cols[$q].Visibility = [System.Windows.Visibility]::Collapsed }
    }
    $oaAttrCount.Text = "izabrano $n od $($a.Table.Rows.Count)"
    $oaAttrInfo.Text = $(if ($a.Table.Rows.Count -eq 0) { 'U bazi nema atributa artikala.' } else { 'Kolone atributa su na kraju tabele (vrijednosti se učitaju uz pretragu; idu i u Excel / PDF).' })
}
# prikazani atributi: @{ Q; Naziv }
function Get-OArtAttrShown {
    $a = $state.OAAttr
    if ($null -eq $a.Table) { return , @() }
    return , @($a.Table.Rows | Where-Object { [bool]$_['Prikazi'] } | ForEach-Object { @{ Q = [int]$_['Q']; Naziv = [string]$_['Naziv'] } })
}
# vrijednosti prikazanih atributa u tabelu rezultata (kolone Atr_<anQid>); vraca poruku greske ili ''
function Add-OArtAttrValues($conn, $dt) {
    # izbor iz config.ini vazi od prve pretrage (spisak atributa se ucita i bez otvaranja izbora kolona)
    $a = $state.OAAttr
    if (($null -eq $a.Table -and (Get-OArtAttrSaved).Count -gt 0) -or ($null -ne $a.Table -and $a.ConnKey -ne "$($conn.Server)/$($conn.Database)")) { Initialize-OArtAttrs }
    $sh = Get-OArtAttrShown
    if ($sh.Count -eq 0 -or $null -eq $dt -or $dt.Rows.Count -eq 0) { return '' }
    $ids = New-Object System.Collections.ArrayList
    $map = @{}
    foreach ($r in $dt.Rows) {
        $id = ([string]$r['Ident']).Trim().ToUpperInvariant()
        if ($id -and -not $map.ContainsKey($id)) { $map[$id] = $r; [void]$ids.Add($id) }
    }
    foreach ($x in $sh) { if (-not $dt.Columns.Contains("Atr_$($x.Q)")) { [void]$dt.Columns.Add("Atr_$($x.Q)", [string]) } }
    try {
        Invoke-OSql $conn $sqlOpArtAttrVals @{ '@ids' = (New-OXmlParam $ids); '@atr' = (New-OXmlParam @($sh | ForEach-Object { $_.Q })) } 'table' 300
    } catch { return 'vrijednosti atributa se ne mogu učitati: ' + $_.Exception.Message }
    foreach ($v in $state.ORes.Tables[0].Rows) {
        $row = $map[([string]$v['Ident']).Trim().ToUpperInvariant()]
        if ($null -eq $row -or $v['V'] -is [System.DBNull]) { continue }
        $row["Atr_$([int]$v['Q'])"] = [string]$v['V']
    }
    return ''
}
$oaAttrHead.Add_Click({
    $a = $state.OAAttr
    $a.Open = -not $a.Open
    Show-Visible $oaAttrPanel $a.Open
    $oaAttrChev.Text = $(if ($a.Open) { [string][char]0xE70D } else { [string][char]0xE76C })
    if ($a.Open) { Initialize-OArtAttrs }
})
$oaAttrNone.Add_Click({
    $a = $state.OAAttr
    if ($null -eq $a.Table) { return }
    $a.Bulk = $true
    try { foreach ($r in $a.Table.Rows) { $r['Prikazi'] = $false } } finally { $a.Bulk = $false }
    Set-OArtAttrVisibility
})
$oaAttrFind.Add_TextChanged({
    $a = $state.OAAttr
    if ($null -eq $a.Table) { return }
    $t = $oaAttrFind.Text.Trim() -replace "'", "''" -replace '([\[\]\*%])', '[$1]'
    $a.Table.DefaultView.RowFilter = $(if ($t) { "Naziv LIKE '%$t%'" } else { '' })
})
function Save-OArtAttrs {
    $a = $state.OAAttr
    if ($null -eq $a.Table) { return }
    $val = (@($a.Table.Rows | Where-Object { [bool]$_['Prikazi'] } | ForEach-Object { ([string]$_['Naziv']) -replace ',', ' ' })) -join ', '
    if ([string]$state.IniSaved['Operacije/ArtikliAtributi'] -cne $val) {
        if (Update-IniFile $IniFile ([ordered]@{ 'Operacije/ArtikliAtributi' = $val })) { $state.IniSaved['Operacije/ArtikliAtributi'] = $val }
    }
}
$oaBrand.ToolTip = 'Vrijednost atributa Brend (sadrži).'
$oaCmbStock.ToolTip = 'Sa zalihom / bez zalihe u objektima izabranim u polju Zaliha iz objekata.'

# ---------- Artikli - Zaliha iz objekata (3.41.0): objekti cije se zalihe sabiraju u koloni i filteru Zaliha ----------
# config.ini [Operacije] ArtikliObjekti: prazno = Podesavanja (SkladistaZaliha), * = svi objekti, inace spisak objekata (zarez).
# Cijene u objektima i dalje racunaju objekti iz Podesavanja. Izbor vazi i za prozor artikla (kolona U zbiru, zbir zaliha).
$oaBtnWh = $oWin.FindName('BtnWhOA'); $oaWhText = $oWin.FindName('TxtWhOA'); $oaPopWh = $oWin.FindName('PopWhOA')
$oaPnlWh = $oWin.FindName('PnlWhOA'); $oaWhFind = $oWin.FindName('TxtWhFindOA'); $oaWhInfo = $oWin.FindName('TxtWhInfoOA')
$state.OAWh = @{ Mode = 'DEF'; List = @(); PopClosed = [datetime]::MinValue; Before = ''; Loaded = $false; Key = '' }
function Get-OArtWhUnique($vals) {
    $seen = @{}
    $out = New-Object System.Collections.ArrayList
    foreach ($v in $vals) {
        $t = ([string]$v).Trim()
        if ($t -and -not $seen.ContainsKey($t.ToUpperInvariant())) { $seen[$t.ToUpperInvariant()] = 1; [void]$out.Add($t) }
    }
    return , $out
}
function Get-OArtWhSig($vals) { return ((@($vals) | ForEach-Object { ([string]$_).Trim().ToUpperInvariant() } | Where-Object { $_ } | Sort-Object -Unique) -join '|') }
function Read-OArtWhSaved {
    $raw = ([string]$state.IniSaved['Operacije/ArtikliObjekti']).Trim()
    $state.OAWh.Mode = 'DEF'; $state.OAWh.List = @()
    if ($raw -eq '*') { $state.OAWh.Mode = 'ALL'; return }
    $l = Get-OArtWhUnique ($raw -split '[,;\r\n]+')
    if ($l.Count -gt 0 -and (Get-OArtWhSig $l) -ne (Get-OArtWhSig $StockWarehouses)) { $state.OAWh.Mode = 'LIST'; $state.OAWh.List = [string[]]$l }
}
# izbor za upit: All = svi objekti, List = objekti
function Get-OArtStockWh {
    if ($state.OAWh.Mode -eq 'ALL') { return @{ All = $true; List = [string[]]@() } }
    if ($state.OAWh.Mode -eq 'LIST' -and @($state.OAWh.List).Count -gt 0) { return @{ All = $false; List = [string[]]@($state.OAWh.List) } }
    $d = Get-OArtWhUnique $StockWarehouses
    return @{ All = $false; List = [string[]]$d }
}
function Get-OArtWhCount([int]$n) {
    if ($n % 10 -eq 1 -and $n % 100 -ne 11) { return "$n objekat" }
    if ($n % 10 -ge 2 -and $n % 10 -le 4 -and ($n % 100 -lt 12 -or $n % 100 -gt 14)) { return "$n objekta" }
    return "$n objekata"
}
function Update-OArtWhText {
    $w = Get-OArtStockWh
    $n = $w.List.Count
    $oaWhText.Text = $(switch ($state.OAWh.Mode) {
        'ALL'  { 'Svi objekti' }
        'LIST' { if (@($state.OAWh.List).Count -eq 0) { 'Nijedan objekat' } elseif ($n -eq 1) { $w.List[0] } else { Get-OArtWhCount $n } }
        default { "Podrazumijevani ($n)" }
    })
    $oaBtnWh.ToolTip = Get-OArtWhTip
    if ($null -ne $oiCmbStock) { $oiCmbStock.ToolTip = "Uslov pretrage (Traži): sa zalihom / bez zalihe u objektima izabranim u Artiklima (Zaliha iz objekata).`n" + (Get-OArtWhTip) }   # Slike (3.44.0)
}
function Get-OArtWhTip {
    $w = Get-OArtStockWh
    return $(if ($w.All) { 'Zaliha: zbir svih objekata' } else { "Zaliha: zbir objekata`n" + ($w.List -join "`n") })
}
function Get-OArtWhKey { return "$($state.OAWh.Mode)|" + (Get-OArtWhSig $state.OAWh.List) }
# spisak objekata (sifarnik objekata, kao u Izvjestajima) - ucitava se pri prvom otvaranju
function Initialize-OArtWhList {
    $oaPnlWh.Children.Clear()
    $dt = $null; $err = ''
    $conn = $state.OAConn
    if ($null -eq $conn) { $conn = Get-OConn $oaStatus }
    if ($conn) { try { $dt = Get-ORepObjList $conn } catch { $err = $_.Exception.Message } }
    $seen = @{}
    $items = New-Object System.Collections.ArrayList
    if ($null -ne $dt) {
        foreach ($r in $dt.Rows) {
            $c = ([string]$r['Sifra']).Trim()
            if (-not $c -or $seen.ContainsKey($c.ToUpperInvariant())) { continue }
            $seen[$c.ToUpperInvariant()] = 1
            $nm = ([string]$r['Naziv']).Trim()
            [void]$items.Add(@{ Code = $c; Text = $(if ($nm -and $nm -ne $c) { "$c  ·  $nm" } else { $c }) + $(if (-not [bool]$r['Aktivan']) { '  (neaktivan)' } else { '' }); On = [bool]$r['Aktivan'] })
        }
    }
    foreach ($c in @(@($StockWarehouses) + @($state.OAWh.List))) {
        $c = ([string]$c).Trim()
        if (-not $c -or $seen.ContainsKey($c.ToUpperInvariant())) { continue }
        $seen[$c.ToUpperInvariant()] = 1
        [void]$items.Add(@{ Code = $c; Text = "$c  (nema u šifarniku objekata)"; On = $true })
    }
    foreach ($it in $items) {
        $cb = New-Object System.Windows.Controls.CheckBox
        $cb.Content = $it.Text; $cb.Tag = $it.Code; $cb.Margin = New-Object System.Windows.Thickness(4, 3, 4, 3)
        if (-not $it.On) { $cb.Opacity = 0.6 }
        $cb.Add_Click({ param($s, $e) Update-OArtWhFromChecks })
        [void]$oaPnlWh.Children.Add($cb)
    }
    $state.OAWh.Loaded = ($null -ne $dt)
    $state.OAWh.Key = $(if ($conn) { "$($conn.Server)|$($conn.Database)" } else { '' })
    $oaWhInfo.Text = $(if ($err) { "Spisak objekata se ne može učitati: $err" } elseif ($null -eq $dt) { 'Spisak objekata se učitava poslije prijave na bazu.' } else { '' })
    $oaWhInfo.Visibility = $(if ($oaWhInfo.Text) { 'Visible' } else { 'Collapsed' })
}
function Sync-OArtWhChecks {
    $w = Get-OArtStockWh
    $set = @{}
    foreach ($c in $w.List) { $set[$c.ToUpperInvariant()] = 1 }
    $none = ($state.OAWh.Mode -eq 'LIST' -and @($state.OAWh.List).Count -eq 0)
    foreach ($cb in $oaPnlWh.Children) { $cb.IsChecked = ((-not $none) -and ($w.All -or $set.ContainsKey(([string]$cb.Tag).ToUpperInvariant()))) }
}
function Update-OArtWhFromChecks {
    $on = New-Object System.Collections.ArrayList
    foreach ($cb in $oaPnlWh.Children) { if ($cb.IsChecked -eq $true) { [void]$on.Add([string]$cb.Tag) } }
    if ($state.OAWh.Loaded -and $on.Count -gt 0 -and $on.Count -eq $oaPnlWh.Children.Count) { $state.OAWh.Mode = 'ALL'; $state.OAWh.List = @() }
    elseif ($on.Count -gt 0 -and (Get-OArtWhSig $on) -eq (Get-OArtWhSig $StockWarehouses)) { $state.OAWh.Mode = 'DEF'; $state.OAWh.List = @() }
    else { $state.OAWh.Mode = 'LIST'; $state.OAWh.List = [string[]]@($on) }
    Update-OArtWhText
}
function Save-OArtWh {
    $v = $(switch ($state.OAWh.Mode) { 'ALL' { '*' } 'LIST' { (@($state.OAWh.List) -join ', ') } default { '' } })
    if ([string]$state.IniSaved['Operacije/ArtikliObjekti'] -ne $v -and (Update-IniFile $IniFile ([ordered]@{ 'Operacije/ArtikliObjekti' = $v }))) { $state.IniSaved['Operacije/ArtikliObjekti'] = $v }
}
$oaBtnWh.Add_Click({
    if (([datetime]::Now - $state.OAWh.PopClosed).TotalMilliseconds -lt 300) { return }
    $state.OAWh.Before = Get-OArtWhKey
    $ck = $(if ($null -ne $state.OAConn) { "$($state.OAConn.Server)|$($state.OAConn.Database)" } else { $state.OAWh.Key })
    if (-not $state.OAWh.Loaded -or $state.OAWh.Key -ne $ck) { Initialize-OArtWhList }
    Sync-OArtWhChecks
    $oaWhFind.Text = ''
    $oaPopWh.IsOpen = $true
})
# zatvaranje: prazan izbor = podrazumijevani; promjena se zapamti, a pronadjeni artikli se odmah preracunaju
$oaPopWh.Add_Closed({
    $state.OAWh.PopClosed = [datetime]::Now
    if ($state.OAWh.Mode -eq 'LIST' -and @($state.OAWh.List).Count -eq 0) { $state.OAWh.Mode = 'DEF'; Update-OArtWhText }
    if ((Get-OArtWhKey) -eq $state.OAWh.Before) { return }
    Save-OArtWh
    if ($oaGrid.ItemsSource -is [System.Data.DataView]) { Request-OArtRefresh }       # 3.43.1: ne ako je klik na Trazi vec pretrazio
})
$oaWhFind.Add_TextChanged({
    $t = $oaWhFind.Text.Trim()
    foreach ($cb in $oaPnlWh.Children) {
        $cb.Visibility = $(if (-not $t -or ([string]$cb.Content).IndexOf($t, [StringComparison]::OrdinalIgnoreCase) -ge 0) { 'Visible' } else { 'Collapsed' })
    }
})
$oWin.FindName('BtnWhDefOA').Add_Click({ $state.OAWh.Mode = 'DEF'; $state.OAWh.List = @(); Sync-OArtWhChecks; Update-OArtWhText })
$oWin.FindName('BtnWhAllOA').Add_Click({
    if ($state.OAWh.Loaded) { $state.OAWh.Mode = 'ALL'; $state.OAWh.List = @(); Sync-OArtWhChecks }
    else { foreach ($cb in $oaPnlWh.Children) { $cb.IsChecked = $true }; Update-OArtWhFromChecks }
    Update-OArtWhText
})
$oWin.FindName('BtnWhNoneOA').Add_Click({ foreach ($cb in $oaPnlWh.Children) { $cb.IsChecked = $false }; $state.OAWh.Mode = 'LIST'; $state.OAWh.List = @(); Update-OArtWhText })
Read-OArtWhSaved
Update-OArtWhText

# Znak % u poljima pretrage (podsjetnik u tooltipu)
$pctTip = "`n% = bilo šta: 26-1001-% (počinje sa), %BAR (završava se sa), stol%hrast."
$oaClass.ToolTip = "Tačna klasifikacija, npr. P03-02. Sa % = obrazac, npr. P08-01-% (počinje sa P08-01-).`nViše vrijednosti odvojenih zarezom: P08-01-%, P03-02"
foreach ($tb in @($oaSearch, $oaClass, $oaProd, $oaBrand, $odBuyer, $odIssuer, $odClerk, $odCd, $ooBuyer, $ooWh, $ooTypes)) {
    $tb.ToolTip = $(if ($tb.ToolTip) { [string]$tb.ToolTip } else { 'Pretraga (sadrži).' }) + $pctTip
}
foreach ($tb in @($odKeys, $ooKeys, $oaIds, $owIds)) {
    $tb.ToolTip = 'Jedan po redu ili odvojeni zarezom / razmakom. % = bilo šta, npr. 26-1001-% ili 6270%.'
}
