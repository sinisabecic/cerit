
# ---------- DOKUMENTI (tHE_Move) ----------
# ---------- Dokumenti: izbor kolona ----------
$odBtnCols = $oWin.FindName('BtnColsOD'); $odPopCols = $oWin.FindName('PopColsOD'); $odColsList = $oWin.FindName('ColsListOD')
$odColsBase = $oWin.FindName('ColsBaseOD'); $odColsAll = $oWin.FindName('ColsAllOD')
function Set-ODocColumnVisibility {
    foreach ($r in $state.ODColsTable.Rows) {
        $col = $state.ODCols[[string]$r['Key']]
        if ($null -eq $col) { continue }
        $col.Visibility = if ([bool]$r['Prikazi']) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }
    }
}
function Save-ODocColumns {
    $keys = @($state.ODColsTable.Rows | Where-Object { [bool]$_['Prikazi'] } | ForEach-Object { [string]$_['Key'] })
    $val = $keys -join ', '
    if ([string]$state.IniSaved['Operacije/DokumentiKolone'] -cne $val) {
        if (Update-IniFile $IniFile ([ordered]@{ 'Operacije/DokumentiKolone' = $val })) { $state.IniSaved['Operacije/DokumentiKolone'] = $val }
    }
}
function Set-ODocColumnsPreset([bool]$all) {
    $state.ODColsBulk = $true
    try {
        foreach ($r in $state.ODColsTable.Rows) {
            $def = $DocCols | Where-Object { $_.Path -eq [string]$r['Key'] } | Select-Object -First 1
            $r['Prikazi'] = [bool]($all -or $def.Base)
        }
    } finally { $state.ODColsBulk = $false }
    Set-ODocColumnVisibility
}
$state.ODColsTable.add_ColumnChanged({ if (-not $state.ODColsBulk) { Set-ODocColumnVisibility } })
$odColsList.ItemsSource = $state.ODColsTable.DefaultView
$odBtnCols.ToolTip = 'Izbor kolona u tabeli Dokumenti i u izvozu u Excel (izbor se pamti).'
$odBtnCols.Add_Click({
    if (([Environment]::TickCount - [int]$state.ODColsClosed) -lt 300) { return }
    $odPopCols.IsOpen = $true
})
$odColsBase.Add_Click({ Set-ODocColumnsPreset $false })
$odColsAll.Add_Click({ Set-ODocColumnsPreset $true })
$odPopCols.Add_Closed({
    $state.ODColsClosed = [Environment]::TickCount
    Save-ODocColumns
    # Proizvodi ukljuceni, a pretraga je bila bez njih -> ponovi pretragu
    if ($odGrid.ItemsSource -is [System.Data.DataView] -and -not $state.ODProizvodiLoaded -and
        $state.ODCols['ProizvodiKratko'].Visibility -eq [System.Windows.Visibility]::Visible) {
        Invoke-Later $oWin { Update-ODoc }
    }
})

function Update-ODocCount { Update-OCount $odGrid $odMaster $odCount 'dokumenata' $state.ODExtra }

# Zajednicko za Racuni i Narudzbe: brojevi, datumi, vrste
function Get-OKeyFilter($keysTb, $fromTb, $toTb, $typesTb, $statusTb) {
    $keys = Get-OList $keysTb.Text
    $f = ConvertTo-ODate $fromTb.Text
    $t = ConvertTo-ODate $toTb.Text
    if (-not $f.Ok) { Set-Msg $statusTb 'Datum "od" nije ispravan (npr. 01.11.2026).' 'err'; [void]$fromTb.Focus(); return $null }
    if (-not $t.Ok) { Set-Msg $statusTb 'Datum "do" nije ispravan (npr. 17.11.2026).' 'err'; [void]$toTb.Focus(); return $null }
    $od = $f.Value; $do = $t.Value
    if ($keys.Count -gt 0) { $od = $null; $do = $null }         # brojevi imaju prednost - datumi se ne gledaju
    $types = @()
    if ($null -ne $typesTb) { $types = @((Get-OList $typesTb.Text) | ForEach-Object { $_.ToUpperInvariant() }) }
    if (@($types | Where-Object { $_.Length -gt 4 -and -not $_.Contains('%') }).Count -gt 0) { Set-Msg $statusTb 'Vrsta dokumenta ima 4 znaka (npr. 3000, 31A1).' 'err'; [void]$typesTb.Focus(); return $null }
    return @{ Nums = $keys; Od = $od; Do = $do; Types = $types }
}
# Broj dokumenta -> acKey (13 znakova): "26-31A1-000474", "2631A1000474" ili "2631A10000474" -> "2631A10000474".
# $null ako oblik nije poznat (takav broj se trazi po acKeyView).
function ConvertTo-OKey([string]$v) {
    $s = $v.Trim().ToUpperInvariant()
    if ($s -match '^(\d{2})-([0-9A-Z]{4})-(\d{1,7})$') { return $Matches[1] + $Matches[2] + $Matches[3].PadLeft(7, '0') }
    if ($s -match '^\d{2}[0-9A-Z]{4}\d{7}$')         { return $s }
    if ($s -match '^(\d{2}[0-9A-Z]{4})(\d{6})$')      { return $Matches[1] + '0' + $Matches[2] }
    return $null
}
# Brojevi -> parametri: Norm = tacni acKey (indeks), Raw = tacni kako su upisani (acKeyView ako acKey ne nadje),
# KeyPat = obrasci sa % nad acKey (brzo: "26-1001-%" -> acKey LIKE '261001%'), ViewPat = ostali obrasci nad acKeyView.
# Svaka vrijednost nosi redni broj iz polja (P), da se rezultat slozi istim redom.
function Get-OKeyParams($nums) {
    $norm = New-Object System.Collections.ArrayList
    $raw  = New-Object System.Collections.ArrayList
    $kp   = New-Object System.Collections.ArrayList
    $vp   = New-Object System.Collections.ArrayList
    $i = 0
    foreach ($n in $nums) {
        $i++
        $s = $n.Trim().ToUpperInvariant()
        if ($s.Contains('%')) {
            if ($s -match '^(\d{2})-([0-9A-Z]{4})-(\d{0,6})%$') {
                [void]$kp.Add(@{ V = ($Matches[1] + $Matches[2] + $(if ($Matches[3]) { '0' + $Matches[3] } else { '' }) + '%'); P = $i })
            } elseif ($s -match '^(\d{2})-([0-9A-Z]{0,4})%$') {
                [void]$kp.Add(@{ V = ($Matches[1] + $Matches[2] + '%'); P = $i })
            } elseif (-not $s.Contains('-')) {
                [void]$kp.Add(@{ V = (ConvertTo-OPattern $s); P = $i })
            } else {
                [void]$vp.Add(@{ V = (ConvertTo-OPattern $s); P = $i })
            }
            continue
        }
        $k = ConvertTo-OKey $s
        if ($k) { [void]$norm.Add(@{ V = $k; P = $i }) }
        [void]$raw.Add(@{ V = $s; P = $i })
    }
    return @{ Norm = $norm; Raw = $raw; KeyPat = $kp; ViewPat = $vp }
}
# XML spisak sa rednim brojem: <r><i p="1">vrijednost</i>...</r>
function New-OXmlPosParam($items) {
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.Append('<r>')
    foreach ($it in $items) {
        [void]$sb.Append('<i p="').Append([int]$it.P).Append('">').Append([System.Security.SecurityElement]::Escape([string]$it.V)).Append('</i>')
    }
    [void]$sb.Append('</r>')
    return @{ Type = [System.Data.SqlDbType]::Xml; Value = $sb.ToString() }
}
# Upisani brojevi koji nisu u rezultatu (poredi se upisani oblik i acKey)
function Get-OMissingKeys($nums, $dt) {
    $found = @{}
    foreach ($r in $dt.Rows) {
        $found[([string]$r['Kljuc']).Trim().ToUpperInvariant()] = $true
        $found[([string]$r['Broj']).Trim().ToUpperInvariant()] = $true
    }
    return @($nums | Where-Object { -not $_.Contains('%') } | Where-Object {
        $k = ConvertTo-OKey $_
        -not ($found.ContainsKey($_.Trim().ToUpperInvariant()) -or ($k -and $found.ContainsKey($k)))
    })
}

function New-ODateParam($d) { return @{ Type = [System.Data.SqlDbType]::DateTime; Value = $(if ($null -eq $d) { $null } else { [datetime]$d }) } }

# Identi artikala iz polja: samo novi red, zarez i tacka-zarez razdvajaju (ident moze imati razmak, npr. "USLUGA 8").
# Bez % = tacan ident; sa % = obrazac ([ i _ se ne tumace kao dzokeri). Vraca @{ Exact; Pats; All }.
function Get-OIdentFilter([string]$text) {
    $seen = @{}
    $r = @{ Exact = (New-Object System.Collections.ArrayList); Pats = (New-Object System.Collections.ArrayList); All = (New-Object System.Collections.ArrayList)
            Bad = (New-Object System.Collections.ArrayList); Wild = (New-Object System.Collections.ArrayList) }
    foreach ($v in ($text -split '[\r\n,;]+')) {
        $v = $v.Trim().Trim("'", '"')
        if (-not $v) { continue }
        $k = $v.ToUpperInvariant()
        if ($seen.ContainsKey($k)) { continue }
        $seen[$k] = $true
        if ($v.Contains('%')) {
            if ($v.Length -gt 40) { [void]$r.Bad.Add($v); continue }
            [void]$r.Pats.Add(($v -replace '\[', '[[]' -replace '_', '[_]'))
            [void]$r.Wild.Add(([System.Management.Automation.WildcardPattern]::Escape($v)).Replace('%', '*'))
        } else {
            if ($v.Length -gt 16) { [void]$r.Bad.Add($v); continue }       # acIdent je varchar(16)
            [void]$r.Exact.Add($v)
        }
        [void]$r.All.Add($v)
    }
    return $r
}
# Kolone trazenog artikla: vidljive samo poslije pretrage po identima (stara / nova cijena samo ako ima nivelacija)
function Update-ODocAutoCols($dt, [bool]$identSearch) {
    $hasNiv = $false; $hasOther = $false
    if ($identSearch -and $null -ne $dt) {
        foreach ($r in $dt.Rows) { if ([string]$r['Tip'] -eq 'Nivelacija') { $hasNiv = $true } else { $hasOther = $true } }
    }
    foreach ($a in $state.ODAutoCols) {
        $show = $identSearch -and (($a.Kind -eq 'Svi') -or ($a.Kind -eq 'Niv' -and $hasNiv) -or ($a.Kind -eq 'Obicni' -and $hasOther))
        $a.Col.Visibility = $(if ($show) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed })
    }
}

# ---------- period pretrage dokumenata (Danas ... Ova godina; Opciono = polja Datum od / do) ----------
# Datumi se racunaju u trenutku pretrage (aplikacija otvorena preko noci: "Danas" je i dalje danas). Izbor se pamti u
# config.ini [Operacije] DokumentiPeriod.
$ODocPeriods = @('Danas', 'Juče', 'Prethodnih 7 dana', 'Ovaj mjesec', 'Prethodni mjesec', 'Ova godina', 'Bilo kad', 'Opciono')
$ODocPeriodDefault = 'Ovaj mjesec'
$ODocPeriodAny = 'Bilo kad'           # bez ogranicenja datuma: uz brojeve dokumenata (sam se izabere) ili uz ident, kupca, ...
function Get-ODocPeriodRange([string]$p, [datetime]$today) {          # -> @(od, do) ili $null (Opciono)
    $d = $today.Date
    $m1 = [datetime]::new($d.Year, $d.Month, 1)
    switch ($p) {
        'Danas'             { return @($d, $d) }
        'Juče'              { return @($d.AddDays(-1), $d.AddDays(-1)) }
        'Prethodnih 7 dana' { return @($d.AddDays(-6), $d) }                         # danas i 6 dana prije
        'Ovaj mjesec'       { return @($m1, $d) }
        'Prethodni mjesec'  { return @($m1.AddMonths(-1), $m1.AddDays(-1)) }
        'Ova godina'        { return @([datetime]::new($d.Year, 1, 1), $d) }
    }
    return $null
}
function Set-ODocPeriod {
    $p = [string]$odCmbPeriod.SelectedItem
    $custom = ($p -eq 'Opciono')
    foreach ($pn in @($odPnlFrom, $odPnlTo)) { $pn.Visibility = $(if ($custom) { [System.Windows.Visibility]::Visible } else { [System.Windows.Visibility]::Collapsed }) }
    if ($p -eq $ODocPeriodAny) { $odPeriodInfo.Text = 'svi datumi'; return }
    if (-not $custom) {
        $r = Get-ODocPeriodRange $p (Get-Date)
        if ($null -ne $r) { $odFrom.Text = $r[0].ToString('dd.MM.yyyy'); $odTo.Text = $r[1].ToString('dd.MM.yyyy') }
    }
    $odPeriodInfo.Text = $(if ($odKeys.Text.Trim()) { 'ne gleda se (upisani brojevi)' } elseif ($custom) { '' } elseif ($odFrom.Text -eq $odTo.Text) { $odFrom.Text } else { "$($odFrom.Text) – $($odTo.Text)" })
}
# Brojevi dokumenata -> period "Bilo kad" (sa brojevima se datum ionako ne gleda, pa polje to i pokazuje); kad se brojevi
# obrisu, vraca se period koji je bio prije. Rucni izbor perioda dok su brojevi upisani ostaje (nista se ne vraca).
function Sync-ODocPeriodKeys {
    $has = [bool]$odKeys.Text.Trim()
    $cur = [string]$odCmbPeriod.SelectedItem
    if ($has) {
        if ($cur -ne $ODocPeriodAny -and $null -eq $state.ODPeriodBefore -and -not $state.ODPeriodManual) {
            $state.ODPeriodBefore = $(if ($cur) { $cur } else { Get-ODocPeriodSaved })
            $state.ODPeriodAuto = $true
            try { $odCmbPeriod.SelectedItem = $ODocPeriodAny } finally { $state.ODPeriodAuto = $false }
        }
    } elseif ($null -ne $state.ODPeriodBefore -or $state.ODPeriodManual) {
        $state.ODPeriodManual = $false
        $b = $state.ODPeriodBefore
        $state.ODPeriodBefore = $null
        if ($null -ne $b -and $cur -eq $ODocPeriodAny) {
            $state.ODPeriodAuto = $true
            try { $odCmbPeriod.SelectedItem = $b } finally { $state.ODPeriodAuto = $false }
        }
    }
    Set-ODocPeriod                                      # natpis perioda (npr. "ne gleda se") prati polje brojeva
}
function Get-ODocPeriodSaved {
    $s = [string]$state.IniSaved['Operacije/DokumentiPeriod']
    if ($ODocPeriods -contains $s) { return $s }
    return $ODocPeriodDefault
}

function Update-ODoc {
    $conn = Get-OConn $odStatus
    if (-not $conn) { return }
    $odPopTypes.IsOpen = $false
    Set-ODocPeriod                                   # datumi izabranog perioda na dan pretrage
    $anyTime = ([string]$odCmbPeriod.SelectedItem -eq $ODocPeriodAny)
    $noDate = @{ Text = '' }                         # Bilo kad ili upisani brojevi: datumi se ne gledaju (ni ne provjeravaju)
    $skipDates = ($anyTime -or [bool]$odKeys.Text.Trim())
    $flt = Get-OKeyFilter $odKeys $(if ($skipDates) { $noDate } else { $odFrom }) $(if ($skipDates) { $noDate } else { $odTo }) $null $odStatus
    if (-not $flt) { return }
    # izabrane vrste iz liste; bez izbora vazi cijela grupa
    $selTypes = Get-ODocTypesSelected
    $flt.Types = @($selTypes)
    if ($flt.Nums.Count -eq 0 -and $null -eq $flt.Od) {
        # Bilo kad bez brojeva: samo uz filter koji suzi pretragu (ident, kupac, objekat, odgovorni, nosilac troska)
        $narrow = [bool]($odIdents.Text.Trim() -or $odBuyer.Text.Trim() -or $odIssuer.Text.Trim() -or $odClerk.Text.Trim() -or $odCd.Text.Trim())
        if (-not ($anyTime -and $narrow)) {
            Set-Msg $odStatus $(if ($anyTime) { 'Bilo kad: upiši brojeve dokumenata, ident artikla, kupca, objekat, odgovornog ili nosioca troška - bez toga bi se pretraživali svi dokumenti.' } else { 'Izaberi period ili upiši datum od (Opciono), ili brojeve dokumenata - bez toga bi se pretraživali svi dokumenti.' }) 'err'
            return
        }
    }
    $kp = Get-OKeyParams $flt.Nums
    $idf = Get-OIdentFilter $odIdents.Text
    if ($idf.Bad.Count -gt 0) {
        Set-Msg $odStatus ("Ident je najviše 16 znakova (obrazac sa % najviše 40) - provjeri: " + ((@($idf.Bad | Select-Object -First 5)) -join ', ')) 'err'
        [void]$odIdents.Focus(); return
    }
    $state.ODConn = $conn
    $keep = Get-OKeep $odGrid 'Kljuc'
    Set-Busy $oWin $true
    Set-Msg $odStatus 'Tražim dokumente...' 'muted'
    Flush-UI $oWin
    try {
        $prm = @{
            '@keys'    = (New-OXmlPosParam $kp.Norm)
            '@views'   = (New-OXmlPosParam $kp.Raw)
            '@keypat'  = (New-OXmlPosParam $kp.KeyPat)
            '@viewpat' = (New-OXmlPosParam $kp.ViewPat)
            '@nk'      = [int]$flt.Nums.Count
            '@types'   = (New-OXmlParam $flt.Types)
            '@nv'      = [int]$flt.Types.Count
            '@od'      = (New-ODateParam $flt.Od)
            '@do'      = (New-ODateParam $flt.Do)
            '@kupac'   = (New-OVarchar (ConvertTo-OLike $odBuyer.Text) 100)
            '@objekat' = (New-OVarchar (ConvertTo-OLike $odIssuer.Text) 100)
            '@tip'     = (New-OVarchar $(if ($odCmbTip.SelectedIndex -gt 0) { [string]$odCmbTip.SelectedItem } else { $null }) 20)
            '@odg'     = @{ Type = [System.Data.SqlDbType]::NVarChar; Size = 200; Value = (ConvertTo-OLike $odClerk.Text) }
            '@grupa'   = [int]$(if ($selTypes.Count -gt 0) { 0 } else { $odCmbGroup.SelectedIndex })
            '@proizvodi' = [int]($state.ODCols['ProizvodiKratko'].Visibility -eq [System.Windows.Visibility]::Visible)
            '@nt'      = (New-OVarchar (ConvertTo-OLike $odCd.Text) 40)
            '@bezNT'   = [int]$(if ($odChkNoCd.IsChecked -eq $true) { 1 } else { 0 })
            '@idents'  = (New-OXmlParam @($idf.Exact))
            '@identpat' = (New-OXmlParam @($idf.Pats))
        }
        Invoke-OSql $conn $sqlOpDocFind $prm 'table' 180
        $dt = $state.ORes.Tables[0]
        $state.ODIdents = $idf
        Update-ODocAutoCols $dt ($idf.All.Count -gt 0)
        [void](Set-OTable $odGrid $dt 'Kljuc' $keep 0)
        $state.ODExtra = ''
        Update-ODocCount
        $state.ODProizvodiLoaded = ($state.ODCols['ProizvodiKratko'].Visibility -eq [System.Windows.Visibility]::Visible)
        $msg = "Pronađeno dokumenata: $($dt.Rows.Count)"
        if ($idf.All.Count -gt 0) {
            $nItems = 0; foreach ($r in $dt.Rows) { $nItems += [int]$r['ArtNadjeno'] }
            $msg += "    |    traženi artikli ($((@($idf.All | Select-Object -First 5)) -join ', ')$(if ($idf.All.Count -gt 5) { ', ...' })): $nItems stavki"
        }
        if ($state.ORes.Tables.Count -gt 1 -and $state.ORes.Tables[1].Rows.Count -gt 0) {
            $tm = $state.ORes.Tables[1].Rows[0]
            $fs = { param($ms) ([double]$ms / 1000).ToString('0.0') + ' s' }
            $msg += "    |    trajanje: brojevi $(& $fs $tm['Brojevi']), filteri $(& $fs $tm['Filteri']), stavke $(& $fs $tm['Stavke']), prikaz $(& $fs $tm['Prikaz'])"
        }
        if ($flt.Nums.Count -gt 0) {
            $miss = Get-OMissingKeys $flt.Nums $dt
            if ($miss.Count -gt 0) { $msg += "    |    nisu pronađeni ($($miss.Count)): " + ((@($miss | Select-Object -First 20)) -join ', ') }
        }
        Set-Msg $odStatus $msg 'text'
    }
    catch { Set-Msg $odStatus ('Greška: ' + $_.Exception.Message) 'err' }
    finally { Set-Busy $oWin $false }
}

function Select-OCostDrv {
    $conn = Get-OConn $odStatus
    if (-not $conn) { return }
    $r = Show-OPicker $conn 'Izbor nosioca troška' 'Pretraga po šifri ili nazivu nosioca troška (tHE_CostDrv). Enter = traži, dvoklik = izaberi.' $sqlPickCostDrv $PickCdCols
    if ($r) {
        $odNewCd.Text = $r.Sifra
        $odNewCd.ToolTip = "$($r.Sifra)`n$($r.Naziv)"
        $state.ODCdName = $r.Naziv
    }
}

# Upozorenja za racune: proknjizeni i fiskalizovani se mijenjaju samo u ovoj tabeli
function Get-ODocWarn($rows) {
    $posted = @($rows | Where-Object { [string]$_['Proknjizen'] -eq 'DA' })
    $fisk   = @($rows | Where-Object { [string]$_['Fiskalizovan'] -eq 'DA' })
    $w = ''
    if ($posted.Count -gt 0) {
        $w += "`r`n`r`nPAŽNJA: $($posted.Count) od označenih dokumenata je PROKNJIŽENO. Izmjena se upisuje samo u dokument; " +
              'knjiženje (glavna knjiga, kartice) ostaje sa starim podacima dok se dokument ponovo ne proknjiži u Pantheonu.'
    }
    if ($fisk.Count -gt 0) {
        $w += "`r`n`r`nPAŽNJA: $($fisk.Count) od označenih dokumenata je FISKALIZOVANO. Podaci prijavljeni poreskoj upravi se ovim ne mijenjaju."
    }
    return $w
}

function Invoke-ODocSetCd {
    if ($null -eq $state.ODConn -or $odGrid.ItemsSource -isnot [System.Data.DataView]) { Set-Msg $odStatus 'Prvo pretraži dokumente.' 'err'; return }
    $nt = $odNewCd.Text.Trim()
    if (-not $nt) { Set-Msg $odStatus 'Izaberi nosioca troška (dugme Izaberi...).' 'err'; return }
    $sel = Get-OChecked $odGrid
    if ($sel.Count -eq 0) { Set-Msg $odStatus 'Označi bar jedan dokument (klik na red, Ctrl+klik, Ctrl+A = svi).' 'err'; return }
    $conn = $state.ODConn
    $onlyEmpty = ($odChkOnlyEmpty.IsChecked -eq $true)
    $lines = @($sel | ForEach-Object { "$(([string]$_['Broj']).Trim())   $(([string]$_['Kupac']).Trim())   stavki: $($_['Stavki']), bez NT: $($_['BezNT']), sada: $(([string]$_['Nosioci']).Trim())" })
    $scope = if ($onlyEmpty) { 'na stavkama BEZ nosioca troška' } else { 'na SVIM stavkama' }
    $msg = "Postaviti nosioca troška $nt$(if ($state.ODCdName) { " ($($state.ODCdName))" }) $scope za $($sel.Count) označenih dokumenata $(Get-OWhere $conn)?`r`n`r`n" +
           (Format-OList $lines) + (Get-ODocWarn $sel)
    if (-not (Show-Confirm $oWin 'Dokumenti - nosilac troška' $msg 'Postavi' $true)) { return }
    $keys = @($sel | ForEach-Object { [string]$_['Kljuc'] })
    Set-Busy $oWin $true
    try {
        Invoke-OSql $conn $sqlOpDocSetCd @{ '@keys' = (New-OXmlParam $keys); '@nt' = (New-OVarchar $nt 16); '@samoPrazne' = [int]$(if ($onlyEmpty) { 1 } else { 0 }) } 'scalar'
        $n = [int]$state.ORes
        if ($n -lt 0) { Set-Msg $odStatus "Nosilac troška '$nt' ne postoji u tHE_CostDrv - ništa nije izmijenjeno." 'err'; return }
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Dokumenti: nosilac troska -> $nt ($scope), izmijenjeno stavki: $n, dokumenti: " +
                        (($sel | ForEach-Object { "$(([string]$_['Broj']).Trim()) (bilo: $(([string]$_['Nosioci']).Trim()))" }) -join ' ; '))
        Set-Busy $oWin $false
        Update-ODoc
        Set-Msg $odStatus "Nosilac troška $nt upisan na $n stavki ($($sel.Count) dokumenata)." 'ok'
    }
    catch {
        Write-AuditLog "OPER    [$($conn.Server) / $($conn.Database)]  Dokumenti: nosilac troska -> $nt NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $odStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $oWin $false }
}

function Invoke-ODocSetBuyer {
    if ($null -eq $state.ODConn -or $odGrid.ItemsSource -isnot [System.Data.DataView]) { Set-Msg $odStatus 'Prvo pretraži dokumente.' 'err'; return }
    $kupac = $odNewBuyer.Text.Trim()
    if (-not $kupac) { Set-Msg $odStatus 'Izaberi kupca (dugme Izaberi...).' 'err'; return }
    $sel = Get-OChecked $odGrid
    if ($sel.Count -eq 0) { Set-Msg $odStatus 'Označi bar jedan dokument (klik na red, Ctrl+klik, Ctrl+A = svi).' 'err'; return }
    $chg = @($sel | Where-Object { ([string]$_['Kupac']).Trim() -ne $kupac })
    if ($chg.Count -eq 0) { Set-Msg $odStatus "Svi označeni dokumenti već imaju kupca $kupac." 'muted'; return }
    $conn = $state.ODConn
    $lines = @($chg | ForEach-Object { "$(([string]$_['Broj']).Trim())   $(([string]$_['Kupac']).Trim())  ->  $kupac" })
    $msg = "Promijeniti kupca na $($chg.Count) dokumenata $(Get-OWhere $conn)?`r`n`r`n" + (Format-OList $lines) + (Get-ODocWarn $chg)
    if (-not (Show-Confirm $oWin 'Dokumenti - kupac' $msg 'Promijeni kupca' $true)) { return }
    $keys = @($chg | ForEach-Object { [string]$_['Kljuc'] })
    Set-Busy $oWin $true
    try {
        Invoke-OSql $conn $sqlOpDocSetBuyer @{ '@keys' = (New-OXmlParam $keys); '@kupac' = (New-OVarchar $kupac 30) } 'scalar'
        $n = [int]$state.ORes
        if ($n -lt 0) { Set-Msg $odStatus "Kupac '$kupac' ne postoji u tHE_SetSubj - ništa nije izmijenjeno." 'err'; return }
        Write-AuditLog ("OPER    [$($conn.Server) / $($conn.Database)]  Dokumenti: kupac -> $kupac, izmijenjeno: $n : " +
                        (($chg | ForEach-Object { "$(([string]$_['Broj']).Trim()) ($(([string]$_['Kupac']).Trim()))" }) -join ' ; '))
        Set-Busy $oWin $false
        Update-ODoc
        Set-Msg $odStatus "Kupac $kupac upisan na $n dokumenata." 'ok'
    }
    catch {
        Write-AuditLog "OPER    [$($conn.Server) / $($conn.Database)]  Dokumenti: kupac -> $kupac NEUSPJELO: $($_.Exception.Message)"
        Set-Msg $odStatus ('Greška, izmjena nije upisana: ' + $_.Exception.Message) 'err'
    }
    finally { Set-Busy $oWin $false }
}

# ---------- RACUNI: vrste dokumenta (padajuca lista sa vise izbora) ----------
# Grupe su iz upita READ - Neuneseni nosioci troska. Nazivi se citaju iz tPA_SetDocType (jednom po serveru / bazi);
# dok baza nije dostupna, koriste se nazivi iz Pantheona ispod. "Sve vrste" = sve iz tPA_SetDocType.
$DocTypeGroups = @{
    1 = @('3000', '3001', '3002', '3003', '3004', '3005', '3006', '3007', '3008', '3009', '300A', '300C', '3011',
          '3071', '3081', '3090', '3091', '3092', '3093', '3094', '3095', '3096')
    2 = @('3100', '3110', '3111', '3121', '3131', '3141', '3142', '3151', '3161', '3162', '3163', '3164', '3165',
          '3166', '3167', '3168', '3169', '316A', '316B', '316C', '3170', '3171', '3172', '3175', '3181', '3191',
          '3192', '3193', '3194', '3195', '3196', '31A1', '31C2', '32C1')
}
$DocTypeNames = @{
    '3002' = 'Fakturisanje VP BUDVA';              '3003' = 'Fakturisanje VP RADANOVIĆI'
    '3004' = 'Fakturisanje VP ULCINJ';             '3005' = 'Fakturisanje VP STOVARIŠTE BAR'
    '3006' = 'Fakturisanje VP OBJEKAT BAR 1';      '3007' = 'Fakturisanje VP OBJEKAT BAR 2'
    '3008' = 'Fakturisanje VP OBJEKAT BAR 3';      '3009' = 'Fakturisanje VP OBJEKAT BAR 4'
    '300A' = 'Fakturisanje VP TUZI';               '300C' = 'Fakturisanje VP CITY SHOP'
    '3011' = 'Fakturisanje VP OBJEKAT BAR 5';      '3071' = 'Fakturisanje VP SUTOMORE'
    '3081' = 'Fakturisanje VP CERSTYLE';           '3090' = 'Fakturisanje-KO 2021'
    '3091' = 'Fakturisanje VP PC PODGORICA 1';     '3092' = 'Fakturisanje VP PC PODGORICA 2'
    '3093' = 'Fakturisanje VP PC PODGORICA 3';     '3094' = 'Fakturisanje VP PC PODGORICA 4'
    '3095' = 'Fakturisanje VP PC PODGORICA 5';     '3096' = 'Fakturisanje VP PC PODGORICA 6'
    '3121' = 'Fakturisanje MP BUDVA';              '3131' = 'Fakturisanje MP RADANOVIĆI'
    '3141' = 'Fakturisanje MP ULCINJ';             '3142' = 'Fakturisanje MP ULCINJ 2'
    '3151' = 'Fakturisanje MP STOVARIŠTE BAR';     '3161' = 'Fakturisanje 1 MP OBJEKAT BAR'
    '3162' = 'Fakturisanje 2 MP OBJEKAT BAR';      '3163' = 'Fakturisanje 3 MP OBJEKAT BAR'
    '3164' = 'Fakturisanje 4 MP OBJEKAT BAR';      '3165' = 'Fakturisanje MAGA.OŠTEĆENE ROBE PC BAR'
    '3166' = 'Fakturisanje MAG.OŠTEĆENE ROBE PC PODG.'; '3167' = 'Fakturisanje MAG.OŠTEĆENE ROBE ST. PODG.'
    '3168' = 'Fakturisanje MAG.OŠTEĆENE ROBE BUDVA';    '3169' = 'Fakturisanje MAG.OŠTEĆ.ROBE RADANOVIĆI'
    '316A' = 'Fakturisanje MAGA.OŠTEĆENE ROBE TUZI';    '316B' = 'Fakturisanje 5 MP OBJEKAT BAR'
    '316C' = 'Fakturisanje MAGA.OŠT. ROBE CITY SHOP';   '3170' = 'Fakturisanje MAG.OŠTEĆ.ROBE SUTOMORE'
    '3171' = 'Fakturisanje MP SUTOMORE';           '3172' = 'Fakturisanje MAG.OŠTEĆ.ROBE ULCINJ'
    '3175' = 'Fakturisanje CAFFE CEROVO';          '3181' = 'Fakturisanje MP CERSTYLE PG'
    '3191' = 'Fakturisanje 1 MP PC PODGORICA';     '3192' = 'Fakturisanje 2 MP PC PODGORICA'
    '3193' = 'Fakturisanje 3 MP PC PODGORICA';     '3194' = 'Fakturisanje 4 MP PC PODGORICA'
    '3195' = 'Fakturisanje 5 MP PC PODGORICA';     '3196' = 'Fakturisanje 6 MP PC PODGORICA'
    '31A1' = 'Fakturisanje MP TUZI';               '31C2' = 'Fakturisanje MP CITY SHOP'
}

# Nazivi vrsta iz baze (tiho; bez baze ostaju rezervni nazivi)
function Update-ODocTypeCache {
    $server = $oServer.Text.Trim().Replace('"', '')
    $db     = $oDb.Text.Trim()
    $pass   = Get-Pass
    $key    = "$server|$db"
    if ($state.DocTypesKey -eq $key -or -not $server -or -not $db -or -not $pass) { return }
    try {
        Invoke-OSql @{ Server = $server; Database = $db; Pass = $pass } 'SELECT acDocType AS Sifra, acName AS Naziv FROM dbo.tPA_SetDocType ORDER BY acDocType' @{} 'table' 30
        $h = [ordered]@{}
        foreach ($r in $state.ORes.Tables[0].Rows) { $h[([string]$r['Sifra']).Trim()] = ([string]$r['Naziv']).Trim() }
        $state.DocTypes    = $h
        $state.DocTypesKey = $key
    } catch { }
}

function Get-ODocTypesSelected {
    $list = New-Object System.Collections.ArrayList
    if ($state.ODTypes) { foreach ($r in $state.ODTypes.Rows) { if ($r['Izabrano'] -eq $true) { [void]$list.Add(([string]$r['Sifra']).Trim()) } } }
    return ,$list
}

# Lista za izabranu grupu. -Reset: bez prenosa izbora (promjena grupe); inace se izabrane vrste zadrzavaju.
function Update-ODocTypeList([switch]$Reset) {
    $keep = @{}
    if (-not $Reset) { foreach ($c in (Get-ODocTypesSelected)) { $keep[$c] = $true } }
    $g = $odCmbGroup.SelectedIndex
    $codes = if ($g -ge 1) { $DocTypeGroups[$g] }
             elseif ($state.DocTypes) { @($state.DocTypes.Keys) }
             else { @($DocTypeGroups[1]) + @($DocTypeGroups[2]) }
    $dt = New-Object System.Data.DataTable
    [void]$dt.Columns.Add('Izabrano', [bool])
    [void]$dt.Columns.Add('Sifra', [string])
    [void]$dt.Columns.Add('Naziv', [string])
    foreach ($c in $codes) {
        $n = ''
        if ($state.DocTypes -and $state.DocTypes.Contains($c)) { $n = $state.DocTypes[$c] }
        elseif ($DocTypeNames.ContainsKey($c))               { $n = $DocTypeNames[$c] }
        [void]$dt.Rows.Add([bool]$keep.ContainsKey($c), [string]$c, [string]$n)
    }
    $dt.add_ColumnChanged({ if (-not $state.ODTypesBulk) { Update-ODocTypeText } })
    $state.ODTypes = $dt
    $state.ODTypesNamesKey = $state.DocTypesKey
    $odTypesList.ItemsSource = $dt.DefaultView
    Set-ODocTypeFilter
    Update-ODocTypeText
}

function Set-ODocTypeFilter {
    if (-not $state.ODTypes) { return }
    $t = $odTypesSearch.Text.Trim()
    if ($t) {
        Set-CerRowFilter $state.ODTypes.DefaultView (Get-RowLikeAny @('Sifra', 'Naziv') $t)
    } else {
        Set-CerRowFilter $state.ODTypes.DefaultView ''
    }
}

function Update-ODocTypeText {
    $sel = Get-ODocTypesSelected
    $total = if ($state.ODTypes) { $state.ODTypes.Rows.Count } else { 0 }
    if ($sel.Count -eq 0) {
        $odTypesText.Text = switch ($odCmbGroup.SelectedIndex) {
            1 { "Sve veleprodajne ($total)" }
            2 { "Sve maloprodajne ($total)" }
            default { 'Sve vrste' }
        }
        $odTypesText.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        $odTglTypes.ToolTip = 'Klik = izbor jedne ili više vrsta. Bez izbora se traže sve vrste iz grupe.'
    } else {
        $odTypesText.Text = ((@($sel | Select-Object -First 5)) -join ', ') + $(if ($sel.Count -gt 5) { "   +$($sel.Count - 5)" } else { '' })
        $odTypesText.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'TextBrush')
        $names = @(foreach ($r in $state.ODTypes.Rows) { if ($r['Izabrano'] -eq $true) { "$(([string]$r['Sifra']).Trim())  $(([string]$r['Naziv']).Trim())" } })
        $odTglTypes.ToolTip = "Izabrane vrste ($($sel.Count)):`n" + ((@($names | Select-Object -First 30)) -join "`n") + $(if ($names.Count -gt 30) { "`n..." } else { '' })
    }
    $odTypesInfo.Text = "Izabrano: $($sel.Count) od $total"
}

function Clear-ODocTypes {
    $state.ODTypesBulk = $true
    try { if ($state.ODTypes) { foreach ($r in $state.ODTypes.Rows) { if ($r['Izabrano'] -eq $true) { $r['Izabrano'] = $false } } } }
    finally { $state.ODTypesBulk = $false }
    $odTypesSearch.Clear()
    Update-ODocTypeText
}

function Open-ODocTypes {
    # klik koji je upravo zatvorio listu (klik van liste, na samo polje) ne otvara je ponovo
    if (([Environment]::TickCount - [int]$state.ODPopClosed) -lt 300) { $odTglTypes.IsChecked = $false; return }
    Set-Busy $oWin $true
    try { Update-ODocTypeCache } finally { Set-Busy $oWin $false }
    if ($null -eq $state.ODTypes -or $state.ODTypesNamesKey -ne $state.DocTypesKey) { Update-ODocTypeList }
    $odPopTypes.IsOpen = $true
    $odTglTypes.IsChecked = $true
    Invoke-Later $oWin { [void]$odTypesSearch.Focus(); $odTypesSearch.SelectAll() }
}

$odTglTypes.Add_Click({ Open-ODocTypes })
$odPopTypes.Add_Closed({ $state.ODPopClosed = [Environment]::TickCount; $odTglTypes.IsChecked = $false })
$odPopTypes.Child.Add_PreviewKeyDown({
    param($sender, $e)
    if ($e.Key -eq 'Escape') { $odPopTypes.IsOpen = $false; [void]$odTglTypes.Focus(); $e.Handled = $true }
})
$odTypesSearch.Add_TextChanged({ Set-ODocTypeFilter })
$odTypesAll.Add_Click({
    $state.ODTypesBulk = $true
    try { if ($state.ODTypes) { foreach ($d in @($state.ODTypes.DefaultView)) { $d['Izabrano'] = $true; $d.EndEdit() } } }
    finally { $state.ODTypesBulk = $false }
    Update-ODocTypeText
})
$odTypesNone.Add_Click({ Clear-ODocTypes })
$odCmbGroup.Add_SelectionChanged({ Update-ODocTypeList -Reset })
foreach ($p in $ODocPeriods) { [void]$odCmbPeriod.Items.Add($p) }
$odCmbPeriod.Add_SelectionChanged({
    Set-ODocPeriod
    $p = [string]$odCmbPeriod.SelectedItem
    if ($state.ODPeriodAuto) { return }                 # Bilo kad zbog upisanih brojeva (ili povratak) - ne pamti se
    $state.ODPeriodBefore = $null
    $state.ODPeriodManual = [bool]$odKeys.Text.Trim()     # rucni izbor uz upisane brojeve ostaje i dok se brojevi mijenjaju
    if ($p -and $p -ne $ODocPeriodAny -and [string]$state.IniSaved['Operacije/DokumentiPeriod'] -cne $p -and (Update-IniFile $IniFile ([ordered]@{ 'Operacije/DokumentiPeriod' = $p }))) { $state.IniSaved['Operacije/DokumentiPeriod'] = $p }
    if ($p -eq 'Opciono') { Invoke-Later $oWin { [void]$odFrom.Focus(); $odFrom.SelectAll() } }
})
foreach ($tb in @($odFrom, $odTo)) { $tb.Add_TextChanged({ if ([string]$odCmbPeriod.SelectedItem -eq 'Opciono' -and -not $odKeys.Text.Trim()) { $odPeriodInfo.Text = '' } }) }
$odKeys.Add_TextChanged({ Sync-ODocPeriodKeys })
