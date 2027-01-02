# ======================================================================================================================
#  Desni klik (3.40.0): radnje modula u meniju na desni klik za tabele cijele aplikacije
#  Zajednicke radnje (kopiranje, oznake, sortiranje, kolone, izvoz, e-mail) i meni polja za tekst su u 06-Excel-i-email.ps1
#  (Register-CerGridCtx). Stavka sa Btn = klik na dugme prozora (isto ukljucenje / iskljucenje i potvrde kao dugme).
# ======================================================================================================================

# ---------- pomocne radnje ----------
function Get-CerCtxIdents($c) {
    $ids = New-Object System.Collections.ArrayList
    $seen = @{}
    foreach ($r in (Get-CerCtxRows $c)) {
        $v = ''
        try { $v = ([string]$r['Ident']).Trim() } catch { }
        if ($v -and -not $seen.ContainsKey($v.ToUpperInvariant())) { $seen[$v.ToUpperInvariant()] = $true; [void]$ids.Add($v) }
        if ($ids.Count -ge 500) { break }
    }
    return , $ids
}
# bar jedan red na koji se radnja odnosi (oznaceni, inace izabrani / kliknuti) ima vrijednost $val u koloni $col
function Test-CerCtxAnyVal($c, [string]$col, [string]$val) {
    $rs = $(if ($c.Chk) { Get-OChecked $c.Grid } else { Get-CerCtxRows $c })
    if ($rs.Count -eq 0 -and $null -ne $c.Item) { $rs = @($c.Item) }
    foreach ($r in $rs) { try { if (([string]$r[$col]).Trim() -eq $val) { return $true } } catch { } }
    return $false
}
function Test-CerCtxCol($c, [string]$col) { return ($c.Item -is [System.Data.DataRowView] -and $c.Item.DataView.Table.Columns.Contains($col) -and ([string]$c.Item[$col]).Trim()) }
# Operacije - Dokumenti: samo po identima / po kupcu (ostali filteri se ociste)
function Open-CerDocsBy([string]$what, [string[]]$vals) {
    if (-not $Perm.Operacije -or @($vals).Count -eq 0) { return }
    if (-not (Open-CerModule 'Operacije')) { return }
    Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'D'))
    Clear-OFilters 2
    if ($what -eq 'Ident') {
        $odIdents.Text = ($vals -join "`r`n")
        # 3.56.0: dokumenti sa artiklom - uvijek Bilo kad (izbor se ne pamti; Ocisti filtere vraca zapamceni period)
        $state.ODPeriodAuto = $true
        try { $odCmbPeriod.SelectedItem = $ODocPeriodAny } finally { $state.ODPeriodAuto = $false }
        Set-ODocPeriod
    } else { $odBuyer.Text = [string]$vals[0] }
    Update-ODoc
}
# 3.56.0: Operacije - Narudzbenice sa artiklom (Bilo kad)
function Open-CerOrdersBy([string[]]$vals) {
    if (-not $Perm.Operacije -or @($vals).Count -eq 0) { return }
    if (-not (Open-CerModule 'Operacije')) { return }
    Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'O'))
    Clear-OFilters 3
    $ooIdents.Text = ($vals -join "`r`n")
    Set-OOrdPeriodAny
    Update-OOrd
}
# 3.56.0: Operacije - Cijene i akcije - Dokumenti (nivelacije i akcijski popusti Cer IT-a) sa artiklom (Bilo kad)
function Open-CerAkcBy([string[]]$vals) {
    if (-not $Perm.Operacije -or @($vals).Count -eq 0) { return }
    if (-not (Open-CerModule 'Operacije')) { return }
    Select-OPage ([array]::IndexOf([string[]]$OPageKeys, 'C'))
    if ($state.Akc.View -ne 'D') { $akRbDocs.IsChecked = $true }
    Clear-AkcFilters
    $akIdent.Text = ($vals -join ', ')
    $akCmbPeriod.SelectedItem = $ODocPeriodAny                         # Bilo kad se ne pamti
    Set-AkcPeriod
    Update-AkcDocs
}
$CtxDocsByIdent = @{ T = { param($c) if ($c.N -gt 1) { "Dokumenti sa označenim artiklima ($($c.N))" } else { 'Dokumenti sa ovim artiklom' } }
                     Show = { param($c) $Perm.Operacije -and (Test-CerCtxCol $c 'Ident') }
                     Run = { param($c) Open-CerDocsBy 'Ident' (Get-CerCtxIdents $c) } }
$CtxOrdByIdent = @{ T = { param($c) if ($c.N -gt 1) { "Narudžbenice sa označenim artiklima ($($c.N))" } else { 'Narudžbenice sa ovim artiklom' } }
                    Show = { param($c) $Perm.Operacije -and (Test-CerCtxCol $c 'Ident') }
                    Run = { param($c) Open-CerOrdersBy (Get-CerCtxIdents $c) } }
$CtxAkcByIdent = @{ T = { param($c) if ($c.N -gt 1) { "Akcije i popusti nad označenim artiklima ($($c.N))" } else { 'Akcije i popusti nad ovim artiklom' } }
                    Show = { param($c) $Perm.Operacije -and (Test-CerCtxCol $c 'Ident') }
                    Run = { param($c) Open-CerAkcBy (Get-CerCtxIdents $c) }; D = 'nivelacije i akcijski popusti, bilo kad' }
$CtxDocsByBuyer = @{ T = 'Dokumenti ovog kupca'; Show = { param($c) $Perm.Operacije -and (Test-CerCtxCol $c 'Kupac') }
                     Run = { param($c) Open-CerDocsBy 'Kupac' @(([string]$c.Item['Kupac']).Trim()) } }
$CtxPic = @{ T = 'Prikaži sliku artikla'; Show = { param($c) (Test-CerCtxCol $c 'SlikaB') -and [long]$c.Item['SlikaB'] -gt 0 -and (Test-CerCtxCol $c 'Ident') }
             Run = { param($c) Show-APicFull $c.Grid $c.Item } }
$CtxCopyIdent = @{ T = { param($c) if ($c.N -gt 1) { "Kopiraj idente ($($c.N))" } else { 'Kopiraj ident' } }; Show = { param($c) Test-CerCtxCol $c 'Ident' }
                   Run = { param($c) $ids = Get-CerCtxIdents $c; Set-CerClipboard ($ids -join "`r`n") $(if ($ids.Count -eq 1) { "ident $($ids[0])" } else { "$($ids.Count) identa" }) } }
$CtxCopyName = @{ T = { param($c) if ($c.N -gt 1) { "Kopiraj nazive ($($c.N))" } else { 'Kopiraj naziv' } }; Show = { param($c) Test-CerCtxCol $c 'Naziv' }
                  Run = { param($c) $rs = Get-CerCtxRows $c; $l = @(foreach ($r in $rs) { $x = ([string]$r['Naziv']).Trim(); if ($x) { $x } }); Set-CerClipboard ($l -join "`r`n") $(if ($l.Count -eq 1) { 'naziv' } else { "$($l.Count) naziva" }) } }
$CtxCopyDoc = @{ T = { param($c) if ($c.N -gt 1) { "Kopiraj brojeve dokumenata ($($c.N))" } else { 'Kopiraj broj dokumenta' } }; Show = { param($c) Test-CerCtxCol $c 'Broj' }
                 Run = { param($c) $rs = Get-CerCtxRows $c; $l = @(foreach ($r in $rs) { $b = ([string]$r['Broj']).Trim(); if ($b) { $b } }); Set-CerClipboard ($l -join "`r`n") $(if ($l.Count -eq 1) { "broj $($l[0])" } else { "$($l.Count) brojeva" }) } }

# ---------- Operacije ----------
$oBtnMail = $oWin.FindName('BtnMailO')
# 3.43.0: Deaktiviraj / Ukloni sa Webshopa (oznaceni artikli, potvrda kao Primijeni); od kopiranja samo ident, naziv i cijela tabela
Register-CerGridCtx $oaGrid @{
    Items = @(
        @{ T = 'Otvori artikal'; K = 'Dvoklik'; Show = { param($c) Test-CerCtxCol $c 'Ident' }; Run = { param($c) Show-OArticle ([string]$c.Item['Ident']) 'A' } },
        $CtxPic, $CtxDocsByIdent, $CtxOrdByIdent, $CtxAkcByIdent, '-',
        @{ T = { param($c) if ($c.N -gt 1) { "Deaktiviraj označene ($($c.N))" } else { 'Deaktiviraj' } }; Show = { param($c) Test-CerCtxCol $c 'Ident' }
           On = { param($c) Test-CerCtxAnyVal $c 'Aktivan' 'DA' }; Run = { param($c) Invoke-OArtQuickOff 'Aktivan' }
           D = 'Aktivan = Ne (F); artikli koji već nisu aktivni se preskaču' },
        @{ T = { param($c) if ($c.N -gt 1) { "Ukloni označene sa Webshopa ($($c.N))" } else { 'Ukloni sa Webshopa' } }; Show = { param($c) Test-CerCtxCol $c 'Ident' }
           On = { param($c) Test-CerCtxAnyVal $c 'Webshop' 'DA' }; Run = { param($c) Invoke-OArtQuickOff 'Webshop' }
           D = 'Webshop = Ne (F); artikli koji već nisu na webshopu se preskaču' },
        @{ Btn = $oaBtnApply; T = 'Primijeni izabranu izmjenu na označene' }, '-',
        $CtxCopyIdent, $CtxCopyName
    )
    Copy = 'Tabela'
    Count = { Update-OArtCount }; ExportBtn = $oBtnExport; MailBtn = $oBtnMail; RefreshBtn = $oaBtnFind; RefreshT = 'Ponovi pretragu'
}
Register-CerGridCtx $owGrid @{
    Items = @(
        @{ T = 'Otvori artikal'; K = 'Dvoklik'; Show = { param($c) Test-CerCtxCol $c 'Ident' }; Run = { param($c) Show-OArticle ([string]$c.Item['Ident']) 'W' } },
        $CtxCopyIdent, '-', @{ Btn = $owBtnOn }, @{ Btn = $owBtnOff }
    )
    Count = { Update-OWebCount }; ExportBtn = $oBtnExport; MailBtn = $oBtnMail
}
Register-CerGridCtx $oiGrid @{
    Items = @(
        @{ T = 'Otvori artikal'; K = 'Dvoklik'; Show = { param($c) Test-CerCtxCol $c 'Ident' }; Run = { param($c) Show-OArticle ([string]$c.Item['Ident']) 'P' } },
        $CtxDocsByIdent, $CtxOrdByIdent, $CtxAkcByIdent, $CtxCopyIdent, '-', @{ Btn = $oiBtnSave }, @{ Btn = $oiBtnFit }
    )
    Count = { Update-OPicCount }; ExportBtn = $oBtnExport; MailBtn = $oBtnMail; RefreshBtn = $oiBtnFind; RefreshT = 'Ponovi pretragu'
}
Register-CerGridCtx $odGrid @{
    Items = @(
        @{ T = 'Otvori dokument'; K = 'Dvoklik'; Show = { param($c) Test-CerCtxCol $c 'Kljuc' }; Run = { param($c) Show-ODocument 'D' ([string]$c.Item['Kljuc']) } },
        $CtxCopyDoc, $CtxDocsByBuyer, '-',
        @{ Btn = $odBtnSetCd; T = 'Postavi nosioca troška označenim' },
        @{ Btn = $odBtnSetBuyer; T = 'Postavi kupca označenim' }
    )
    Count = { Update-ODocCount }; ExportBtn = $oBtnExport; MailBtn = $oBtnMail; RefreshBtn = $odBtnFind; RefreshT = 'Ponovi pretragu'
}
Register-CerGridCtx $ooGrid @{
    Items = @(
        @{ T = 'Otvori narudžbenicu'; K = 'Dvoklik'; Show = { param($c) Test-CerCtxCol $c 'Kljuc' }; Run = { param($c) Show-ODocument 'O' ([string]$c.Item['Kljuc']) } },
        $CtxCopyDoc, $CtxDocsByBuyer, '-',
        @{ Btn = $ooBtnSetBuyer; T = 'Postavi kupca označenim' }
    )
    Count = { Update-OOrdCount }; ExportBtn = $oBtnExport; MailBtn = $oBtnMail; RefreshBtn = $ooBtnFind; RefreshT = 'Ponovi pretragu'
}
Register-CerGridCtx $ocGrid @{
    Items = @(
        @{ T = 'Otvori artikal'; Show = { param($c) Test-CerCtxCol $c 'Ident' }; Run = { param($c) Show-OArticle ([string]$c.Item['Ident']).Trim() 'D' $state.Prc.Conn $oWin } },
        $CtxDocsByIdent, $CtxOrdByIdent, $CtxAkcByIdent, $CtxCopyIdent
    )
    Count = { Update-OPriceCount }; ExportBtn = $oBtnExport; MailBtn = $oBtnMail; RefreshBtn = $oWin.FindName('BtnFindOC'); RefreshT = 'Ponovi pretragu'
}
Register-CerGridCtx $akGridDoc @{
    Items = @(@{ Btn = $akBtnOpen; K = 'Dvoklik' }, $CtxCopyDoc, '-', @{ Btn = $akBtnRevert })
    ExportBtn = $oBtnExport; MailBtn = $oBtnMail; RefreshBtn = $oWin.FindName('BtnFindAK'); RefreshT = 'Ponovi pretragu'
}
Register-CerGridCtx $akGridItem @{
    Items = @(
        @{ T = 'Otvori artikal'; K = 'Dvoklik'; Show = { param($c) Test-CerCtxCol $c 'Ident' }; Run = { param($c) Show-OArticle ([string]$c.Item['Ident']).Trim() 'D' $state.Akc.Conn $oWin } },
        $CtxDocsByIdent, $CtxOrdByIdent, $CtxAkcByIdent, $CtxCopyIdent, '-', @{ Btn = $akBtnRemItems }
    )
    Count = { Update-AkcItemsHeader }; ExportBtn = $akBtnExpItems
}
# Izvjestaji imaju svoj meni (Izmijeni, Kopiraj, Pregled, Ukljuci, Obrisi); ovdje izvoz, e-mail i osvjezi za zajednicki dio
Register-CerGridCtx $orGrid @{ ExportBtn = $oBtnExport; MailBtn = $oBtnMail; RefreshBtn = $orBtnRefresh }
Register-CerGridCtx $orLog @{                     # 3.54.0: Detalji slanja (mejl, prilog, greska)
    Items = @(@{ T = 'Detalji slanja...'; K = 'Dvoklik'; Show = { param($c) $c.Item -is [System.Data.DataRowView] }; Run = { param($c) Open-ORepLogRow $c.Item } })
    RefreshBtn = $orBtnRefresh
}

# ---------- Sesije ----------
$sBtnMail = $sWin.FindName('BtnMail')
Register-CerGridCtx $sGrid @{
    Items = @(
        @{ Btn = $sBtnKill; T = 'Odjavi označene korisnike' },
        @{ T = { param($c) if ([bool]($c.Item['AutoOn'] -eq $true)) { 'Isključi serversku odjavu za korisnika' } else { 'Uključi serversku odjavu za korisnika' } }
           Show = { param($c) $Perm.Auto -and $state.AutoInstalled -eq $true -and $c.Item -is [System.Data.DataRowView] -and $c.Item.DataView.Table.Columns.Contains('AutoOn') -and $c.Item['IdKorisnika'] -isnot [System.DBNull] }
           Run = { param($c) Invoke-AutoToggleUser $c.Item } },
        '-', @{ Btn = $sBtnLeast; T = 'Prikaži najmanje aktivne' }
    )
    Only = { param($i) Select-OnlyRow $i }; Count = { Update-Counter }
    ExportBtn = $sBtnExport; MailBtn = $sBtnMail; RefreshBtn = $sBtnRefresh; RefreshK = 'F5'
}
Register-CerGridCtx $aGrid @{
    Items = @(@{ Btn = $aBtnSet }, @{ Btn = $aBtnOff })
    Only = { param($i) Select-AOnlyRow $i }; Count = { Update-ACounter }
    ExportBtn = $sBtnExport; MailBtn = $sBtnMail; RefreshBtn = $sBtnRefresh; RefreshK = 'F5'
}
Register-CerGridCtx $lGrid @{ ExportBtn = $sBtnExport; MailBtn = $sBtnMail; RefreshBtn = $sBtnRefresh; RefreshK = 'F5' }

# ---------- Negativne zalihe ----------
Register-CerGridCtx $wGrid @{
    Items = @(@{ Btn = $wBtnF }, @{ Btn = $wBtnT })
    Only = { param($i) Select-WOnlyRow $i }; Count = { Update-WCounter }
    ExportBtn = $wBtnExport; MailBtn = $wWin.FindName('BtnMailW'); RefreshBtn = $wBtnRefresh; RefreshK = 'F5'
}

# ---------- Sifarnici (Korisnici, Objekti, Kupci, Kontakt osobe, SQL prijave) ----------
foreach ($x in $state.KSec) {
    $items = @(@{ T = 'Otvori stavku'; K = 'Dvoklik'; Show = { param($c) $c.Item -is [System.Data.DataRowView] }; Run = { param($c) Show-KRecord $c.Item } })
    if ($x.Def.Key -eq 'Kupci') {
        $items += @{ T = 'Dokumenti ovog kupca'; Show = { param($c) $Perm.Operacije -and (Test-CerCtxCol $c 'Sifra') }; Run = { param($c) Open-CerDocsBy 'Kupac' @(([string]$c.Item['Sifra']).Trim()) } }
        # 3.48.0: novi kupac, obrisi (samo bez veza u bazi)
        $items += '-'
        $items += @{ Btn = $kWin.FindName('BtnBuyNewK'); T = 'Novi kupac...' }
        # 3.59.0: nova sifra kupca (i u svim zapisima koji na nju pokazuju)
        $items += @{ T = 'Promijeni šifru kupca...'; Show = { param($c) (Test-CerCtxCol $c 'Sifra') -and $c.N -le 1 -and ([string]$c.Item['Sifra']).Trim() }
                     Run = { param($c) Invoke-KSubjRename ([string]$c.Item['Sifra']) }; D = 'i u svim dokumentima i zapisima koji na nju pokazuju' }
        $items += @{ T = 'Obriši kupca...'; Show = { param($c) (Test-CerCtxCol $c 'Sifra') -and $c.N -le 1 }; Run = { param($c) Remove-KSubj }; D = 'samo kupac bez ikakvih veza u bazi; ostale deaktiviraj' }
    }
    if ($x.Def.Key -eq 'Korisnici') {
        # 3.46.0: novi korisnik, aktiviraj / deaktiviraj (oznaceni ili ovaj), obrisi (samo bez istorije)
        $items += '-'
        $items += @{ Btn = $kWin.FindName('BtnUsrNewK'); T = 'Novi korisnik...' }
        $items += @{ T = { param($c) $a = $(if (Test-CerCtxAnyVal $c 'Aktivan' 'DA') { 'Deaktiviraj' } else { 'Aktiviraj' }); if ($c.N -gt 1) { "$a označene ($($c.N))" } else { $a } }
                     Show = { param($c) Test-CerCtxCol $c 'KorisnickoIme' }; Run = { param($c) Invoke-KUsrActive }
                     D = 'Aktivan = NE / DA u Pantheonu; po izboru i SQL login' }
        $items += @{ T = 'Obriši korisnika...'; Show = { param($c) (Test-CerCtxCol $c 'KorisnickoIme') -and $c.N -le 1 }; Run = { param($c) Remove-KUsr }
                     D = 'samo korisnik bez istorije; ostale deaktiviraj' }
        # 3.47.0: SQL prijava korisnika (lozinka, baza, uloga); nova ako je nema
        # 3.57.0: novo korisnicko ime (prijava + korisnik u Pantheonu), lozinka ostaje
        $items += @{ T = 'Promijeni korisničko ime...'; Show = { param($c) (Test-CerCtxCol $c 'KorisnickoIme') -and $c.N -le 1 -and ([string]$c.Item['KorisnickoIme']).Trim() }
                     Run = { param($c) Invoke-KUsrRename ([string]$c.Item['KorisnickoIme']) ([int]$c.Item['Id']) }; D = 'prijava na SQL Serveru i korisnik u Pantheonu; lozinka ostaje ista' }
        $items += @{ T = 'SQL prijava korisnika...'; Show = { param($c) (Test-CerCtxCol $c 'KorisnickoIme') -and $c.N -le 1 }
                     Run = { param($c) Show-KSqlLogin ([string]$c.Item['KorisnickoIme']).Trim() -OrNew }; D = 'podrazumijevana baza, korisnik u bazi, uloge (lozinka se mijenja u Pantheonu)' }
    }
    if ($x.Def.Key -eq 'Kontakti') {
        # 3.47.0: nova kontakt osoba; korisnik Pantheona od kontakt osobe 1 bez prijave
        $items += '-'
        $items += @{ Btn = $kWin.FindName('BtnCntNewK'); T = 'Nova kontakt osoba...' }
        $items += @{ T = 'Nova kontakt osoba ovog subjekta...'; Show = { param($c) (Test-CerCtxCol $c 'Subjekat') -and $c.N -le 1 }; Run = { param($c) Show-KCntNew ([string]$c.Item['Subjekat']).Trim() } }
        $items += @{ T = 'Obriši kontakt osobu...'; Show = { param($c) (Test-CerCtxCol $c 'Subjekat') -and $c.N -le 1 -and -not ([string]$c.Item['Prijava']).Trim() }; Run = { param($c) Remove-KCnt } }
        $items += @{ T = 'Napravi korisnika Pantheona...'; Show = { param($c) (Test-CerCtxCol $c 'Subjekat') -and $c.N -le 1 -and -not ([string]$c.Item['Prijava']).Trim() -and [int]$c.Item['Rb'] -eq 1 }
                     Run = { param($c) New-KUsrFromContact $c.Item }; D = 'kontakt osoba 1 dobija prijavu (Novi korisnik)' }
    }
    if ($x.Def.Key -eq 'Dostava') {                                            # 4.21.0
        $items += '-'
        $items += @{ Btn = $kWin.FindName('BtnDelNewK'); T = 'Novi način dostave...' }
        $items += @{ T = 'Promijeni šifru dostave...'; Show = { param($c) (Test-CerCtxCol $c 'Sifra') -and $c.N -le 1 -and ([string]$c.Item['Sifra']).Trim() }   # 4.22.0
                     Run = { param($c) Invoke-KDelRename ([string]$c.Item['Sifra']) }; D = 'i u svim dokumentima i zapisima koji je koriste' }
        $items += @{ T = 'Obriši način dostave...'; Show = { param($c) (Test-CerCtxCol $c 'Sifra') -and $c.N -le 1 }; Run = { param($c) Remove-KDel }; D = 'samo ako se nigdje ne koristi; ostale deaktiviraj' }
    }
    if ($x.Def.Key -eq 'SqlPrijave') {
        $items += '-'
        $items += @{ Btn = $kWin.FindName('BtnSqlNewK'); T = 'Nova SQL prijava...' }
        # 3.56.0: promjena naziva (login) - forma prijave sa kursorom u polju Prijava; lozinka i uloge ostaju
        $items += @{ T = 'Promijeni naziv prijave...'; Show = { param($c) (Test-CerCtxCol $c 'Login') -and $c.N -le 1 -and ([string]$c.Item['Tip']).Trim() -eq 'SQL' }
                     Run = { param($c) Show-KSqlLogin ([string]$c.Item['Login']).Trim() -Rename }; D = 'lozinka, uloge i prava ostaju; korisniku Pantheona i ime u Pantheonu' }
        # 3.51.0: oznacene prijave (ili izabrana): uloge u bazi / na serveru, brisanje - lozinka se ne dira
        $items += @{ T = 'Uloge u bazi (označene)...'; Show = { param($c) Test-CerCtxCol $c 'Login' }; Run = { param($c) Show-KSqlBulkRoles 'db' }; D = 'dodaj / ukloni uloge u bazi svima odjednom - lozinka se ne dira' }
        $items += @{ T = 'Uloge na serveru (označene)...'; Show = { param($c) Test-CerCtxCol $c 'Login' }; Run = { param($c) Show-KSqlBulkRoles 'srv' }; D = 'sysadmin i ostale serverske uloge - lozinka se ne dira' }
        $items += @{ T = 'Obriši SQL prijavu / označene...'; Show = { param($c) Test-CerCtxCol $c 'Login' }; Run = { param($c) Remove-KSqlLogins }; D = 'korisnik Pantheona se briše u Korisnici' }   # 3.50.0 / 3.51.0
    }
    $items += '-'
    $items += @{ Btn = $kWin.FindName('BtnApplyK'); T = 'Primijeni izabranu izmjenu na označene' }
    Register-CerGridCtx $x.Grid @{
        Items = $items; Count = { Update-KCount }
        ExportBtn = $kWin.FindName('BtnExportK'); MailBtn = $kWin.FindName('BtnMailK'); RefreshBtn = $kWin.FindName('BtnRefreshK'); RefreshK = 'F5'
    }
}
