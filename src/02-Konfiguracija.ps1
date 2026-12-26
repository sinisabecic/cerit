
# =====================================================================
#  CONFIG.INI
# =====================================================================
# Fajl stoji pored skripte (ili pored CerIT.exe - pokretac 4.0.0 javi svoju putanju, $CerExe).
# $CerAppDir postavlja CerIT.ps1 kad se aplikacija pokrece iz izvornog koda (moduli u src\)
$AppDir  = if ($CerAppDir) { $CerAppDir } elseif ($CerExe) { Split-Path -Parent $CerExe } elseif ($PSScriptRoot) { $PSScriptRoot } else { Split-Path -Parent ([System.Diagnostics.Process]::GetCurrentProcess().MainModule.FileName) }
$IniFile = Join-Path $AppDir 'config.ini'
# Razvoj: izvorni kod (CerIT.ps1 + src\) ili izdanje u dist\ projekta (iznad je alati\Build-CerIT.ps1). Tada je folder izdanja
# poznat (dist\), pa se u config.ini upisuje sam, a objavljivanje verzija je ukljuceno. Kod ostalih korisnika je prazno.
$DevDistDir = $(
    if ($CerAppDir) { Join-Path $CerAppDir 'dist' }
    elseif ((Split-Path -Leaf $AppDir) -ieq 'dist' -and (Test-Path -LiteralPath (Join-Path (Split-Path -Parent $AppDir) 'alati\Build-CerIT.ps1'))) { $AppDir }
    else { '' })
$cfgDir  = Join-Path $env:APPDATA 'CerIT'             # podrazumijevana fascikla audit loga
$legacyDir = Join-Path $env:APPDATA 'SSMS-NetOnly'    # stara fascikla (prije preimenovanja u Cer IT): config.json, audit.log
$oldJson = Join-Path $legacyDir 'config.json'
$IniUtf8 = New-Object System.Text.UTF8Encoding($true)   # UTF-8 sa BOM-om (Notepad ispravno prikazuje č, ć, đ)

# Poruke o config.ini za statusnu liniju glavnog prozora
$IniNotes = New-Object System.Collections.ArrayList
function Add-IniNote([string]$text, [string]$kind = 'muted') { [void]$IniNotes.Add([pscustomobject]@{ Text = $text; Kind = $kind }) }

# Cita ini u @{ 'Sekcija' = @{ 'Kljuc' = 'vrijednost' } }. Nazivi nisu osjetljivi na velika/mala slova
# (PowerShell hashtable). ; ili # na pocetku linije = komentar. Vrijednost u navodnicima se "otpakuje".
function Read-Ini([string]$path) {
    $ini = @{ '' = @{} }
    $sec = ''
    foreach ($line in [System.IO.File]::ReadAllLines($path)) {
        $l = $line.Trim()
        if (-not $l -or $l.StartsWith(';') -or $l.StartsWith('#')) { continue }
        if ($l -match '^\[(.+)\]$') {
            $sec = $Matches[1].Trim()
            if (-not $ini.ContainsKey($sec)) { $ini[$sec] = @{} }
            continue
        }
        $i = $l.IndexOf('=')
        if ($i -lt 1) { continue }
        $v = $l.Substring($i + 1).Trim()
        if ($v.Length -ge 2 -and $v.StartsWith('"') -and $v.EndsWith('"')) { $v = $v.Substring(1, $v.Length - 2) }
        $ini[$sec][$l.Substring(0, $i).Trim()] = $v
    }
    return $ini
}

function Get-IniValue($ini, [string]$section, [string]$key, [string]$default = '') {
    if ($ini.ContainsKey($section) -and $ini[$section].ContainsKey($key) -and $ini[$section][$key] -ne '') {
        return [string]$ini[$section][$key]
    }
    return $default
}

# Upisuje vrijednosti u config.ini, cuvajuci komentare i redoslijed linija.
# $updates = [ordered]@{ 'Sekcija/Kljuc' = 'vrijednost'; ... }. Kljuc koji ne postoji se dodaje na kraj
# sekcije, a sekcija koja ne postoji na kraj fajla. Vraca $true ako je upis uspio.
function Update-IniFile([string]$path, $updates) {
    try {
        $lines = New-Object 'System.Collections.Generic.List[string]'
        if (Test-Path -LiteralPath $path) { $lines.AddRange([string[]][System.IO.File]::ReadAllLines($path)) }
        foreach ($u in $updates.GetEnumerator()) {
            $parts   = ([string]$u.Key).Split('/', 2)
            $section = $parts[0]; $key = $parts[1]; $val = [string]$u.Value
            $inSec = $false; $secEnd = -1; $found = $false
            for ($i = 0; $i -lt $lines.Count; $i++) {
                $l = $lines[$i].Trim()
                if ($l -match '^\[(.+)\]$') {
                    $inSec = ($Matches[1].Trim() -eq $section)
                    if ($inSec) { $secEnd = $i }
                    continue
                }
                if (-not $inSec) { continue }
                if ($l) { $secEnd = $i }                                   # zadnja neprazna linija sekcije
                if ($l.StartsWith(';') -or $l.StartsWith('#')) { continue }
                $eq = $l.IndexOf('=')
                if ($eq -ge 1 -and $l.Substring(0, $eq).Trim() -eq $key) {
                    $lines[$i] = $l.Substring(0, $eq).Trim() + ' =' + $(if ($val) { ' ' + $val } else { '' })
                    $found = $true
                    break
                }
            }
            if (-not $found) {
                $newLine = "$key =" + $(if ($val) { ' ' + $val } else { '' })
                if ($secEnd -ge 0) { $lines.Insert($secEnd + 1, $newLine) }
                else {
                    if ($lines.Count -gt 0 -and $lines[$lines.Count - 1].Trim()) { $lines.Add('') }
                    $lines.Add("[$section]")
                    $lines.Add($newLine)
                }
            }
        }
        [System.IO.File]::WriteAllLines($path, $lines, $IniUtf8)
        return $true
    }
    catch { return $false }
}

# 3.53.0: zamjenjuje sve kljuceve jedne sekcije novim ($pairs = [ordered]@{ Kljuc = vrijednost }); komentari u sekciji
# ostaju. Prazna lista uklanja kljuceve (i sekciju, ako u njoj nema komentara). Ostatak fajla se ne dira.
function Set-IniSection([string]$path, [string]$section, $pairs) {
    try {
        $lines = New-Object 'System.Collections.Generic.List[string]'
        if (Test-Path -LiteralPath $path) { $lines.AddRange([string[]][System.IO.File]::ReadAllLines($path)) }
        $new = New-Object 'System.Collections.Generic.List[string]'
        foreach ($e in $pairs.GetEnumerator()) { $v = [string]$e.Value; $new.Add("$($e.Key) =" + $(if ($v) { ' ' + $v } else { '' })) }
        $start = -1; $end = $lines.Count
        for ($i = 0; $i -lt $lines.Count; $i++) {
            if ($lines[$i].Trim() -match '^\[(.+)\]$') {
                if ($start -ge 0) { $end = $i; break }
                if ($Matches[1].Trim() -eq $section) { $start = $i }
            }
        }
        if ($start -lt 0) {
            if ($new.Count -eq 0) { return $true }
            if ($lines.Count -gt 0 -and $lines[$lines.Count - 1].Trim()) { $lines.Add('') }
            $lines.Add("[$section]"); $lines.AddRange($new)
        } else {
            $keep = New-Object 'System.Collections.Generic.List[string]'
            for ($i = $start + 1; $i -lt $end; $i++) { $l = $lines[$i].Trim(); if ($l.StartsWith(';') -or $l.StartsWith('#')) { $keep.Add($lines[$i]) } }
            $lines.RemoveRange($start, $end - $start)
            if ($keep.Count -gt 0 -or $new.Count -gt 0) {
                $blk = New-Object 'System.Collections.Generic.List[string]'
                $blk.Add("[$section]"); $blk.AddRange($keep); $blk.AddRange($new)
                if ($start -lt $lines.Count) { $blk.Add('') }                   # prazan red prije sljedece sekcije
                $lines.InsertRange($start, $blk)
            } elseif ($start -gt 0 -and -not $lines[$start - 1].Trim() -and ($start -ge $lines.Count -or -not $lines[$start].Trim())) {
                $lines.RemoveAt($start - 1)                                       # bez dva prazna reda zaredom
            }
        }
        [System.IO.File]::WriteAllLines($path, $lines, $IniUtf8)
        return $true
    }
    catch { return $false }
}

function ConvertTo-Bool([string]$v, [bool]$default) {
    switch -Regex ($v.Trim().ToLower()) {
        '^(1|da|true|yes|on)$'  { return $true }
        '^(0|ne|false|no|off)$' { return $false }
    }
    return $default
}

function ConvertTo-PosInt([string]$v, [int]$default) {
    $n = 0
    if ([int]::TryParse($v.Trim(), [ref]$n) -and $n -gt 0) { return $n }
    return $default
}

# ---------- Sablon (pravi se ako config.ini ne postoji) ----------
$IniTemplate = Get-CerText 'resursi\config_sablon.ini'

if (-not (Test-Path -LiteralPath $IniFile)) {
    # Nema config.ini -> napravi ga sa licencom "korisnik". Server/baza/putanja se preuzimaju iz starog config.json.
    $mig = @{ Server = ''; Database = 'Pantheon'; Path = $DefaultPath }
    if (Test-Path -LiteralPath $oldJson) {
        try {
            $j = Get-Content -LiteralPath $oldJson -Raw | ConvertFrom-Json
            foreach ($k in @('Server', 'Database', 'Path')) { if ($j.$k) { $mig[$k] = [string]$j.$k } }
        } catch { }
    }
    $txt = $IniTemplate.Replace('__TIP__', 'korisnik').Replace('__LOGIN__', $DefaultLogin).Replace('__SERVER__', $mig.Server).
                        Replace('__DB__', $mig.Database).Replace('__PATH__', $mig.Path).
                        Replace('__OBJAVA__', $(if ($DevDistDir) { '1' } else { '0' })).Replace('__IZDANJA__', $DevDistDir)
    $txt = $txt.Replace("`r`n", "`n").Replace("`n", "`r`n")
    try {
        [System.IO.File]::WriteAllText($IniFile, $txt, $IniUtf8)
        Add-IniNote "Napravljen je novi config.ini (licenca: korisnik):`n$IniFile`nPostavi tip licence i ponovo pokreni aplikaciju." 'err'
    }
    catch { Add-IniNote "config.ini ne postoji i ne može da se napravi: $($_.Exception.Message)" 'err' }
}

$ini = @{ '' = @{} }
if (Test-Path -LiteralPath $IniFile) {
    try { $ini = Read-Ini $IniFile }
    catch { Add-IniNote "Greška pri čitanju config.ini: $($_.Exception.Message)" 'err' }
}

# ---------- Licenca ----------
# Napomena: licenca je organizaciono ogranicenje u samoj aplikaciji. Ko moze da mijenja config.ini,
# moze da promijeni i licencu - zato fajl na racunarima moderatora zastiti NTFS pravima (samo citanje).
$roleRaw = (Get-IniValue $ini 'Licenca' 'Tip' 'korisnik').Trim().ToLower()
$Role = switch -Regex ($roleRaw) {
    '^(administrator|admin)$' { 'admin'; break }
    '^(moderator|mod)$'       { 'mod';   break }
    '^(korisnik|user)$'       { 'user';  break }
    default                   { 'user' }
}
if ($roleRaw -notmatch '^(administrator|admin|moderator|mod|korisnik|user)$') {
    Add-IniNote "Nepoznat tip licence '$roleRaw' u config.ini - koristi se 'korisnik'." 'err'
}
$RoleName = @{ admin = 'Administrator'; mod = 'Moderator'; user = 'Korisnik' }[$Role]
$Perm = @{
    SSMS   = ($Role -eq 'admin')
    Sesije = ($Role -eq 'admin' -or $Role -eq 'mod')
    Zalihe = ($Role -eq 'admin' -or $Role -eq 'mod')
    Operacije = ($Role -eq 'admin' -or $Role -eq 'mod')    # modul Operacije; samo administrator: ($Role -eq 'admin')
    Sifarnici = ($Role -eq 'admin' -or $Role -eq 'mod')    # Sifarnici (korisnici, objekti, kupci) - samo pregled
    Auto   = ($Role -eq 'admin' -or $Role -eq 'mod')    # automatska odjava; samo administrator: ($Role -eq 'admin')
}
$AnyPerm = $Perm.SSMS -or $Perm.Sesije -or $Perm.Zalihe -or $Perm.Operacije

# ---------- Nalog, SQL, SSMS, Sesije, Evidencija ----------
$LoginUser    = Get-IniValue $ini 'Prijava' 'Nalog' $DefaultLogin
# Folder izdanja projekta: ako ga u config.ini nema (npr. config.ini iz starije verzije), upise se sam - samo u razvoju
if ($DevDistDir -and -not (Get-IniValue $ini 'Azuriranje' 'FolderIzdanja' '').Trim()) {
    $updIni = [ordered]@{ 'Azuriranje/FolderIzdanja' = $DevDistDir }
    if ((Get-IniValue $ini 'Azuriranje' 'Objavljivanje' '?') -eq '?') { $updIni['Azuriranje/Objavljivanje'] = '1' }     # izricito 0 se postuje
    if (Update-IniFile $IniFile $updIni) {
        try { $ini = Read-Ini $IniFile } catch { }
        Add-IniNote "U config.ini je upisan folder izdanja za objavu verzija: $DevDistDir" 'ok'
    }
}
# Azuriranje: [Azuriranje] Provjera (1/0), Objavljivanje (1 samo kod programera: dugme Objavi novu verziju), FolderIzdanja (dist\)
$UpdCheckOn = ConvertTo-Bool (Get-IniValue $ini 'Azuriranje' 'Provjera' '1') $true
$UpdPublish = ConvertTo-Bool (Get-IniValue $ini 'Azuriranje' 'Objavljivanje' '0') $false
$UpdFolder  = [Environment]::ExpandEnvironmentVariables((Get-IniValue $ini 'Azuriranje' 'FolderIzdanja' '').Trim())
$SqlEncrypt   = ConvertTo-Bool   (Get-IniValue $ini 'SQL' 'Sifrovanje' '1') $true
$IdleWarnMin  = ConvertTo-PosInt (Get-IniValue $ini 'Sesije' 'NeaktivnostUpozorenjeMin') 60
$IdleStaleMin = ConvertTo-PosInt (Get-IniValue $ini 'Sesije' 'NeaktivnostKriticnoMin') 480
$DefaultTopN  = ConvertTo-PosInt (Get-IniValue $ini 'Sesije' 'NajmanjeAktivni') 10
$kol = Get-IniValue $ini 'Sesije' 'Kolone'
if ($kol) {
    $kolList = @($kol -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
    if ($kolList.Count -gt 0) { $VisibleColumns = $kolList }
}
$auditRaw  = Get-IniValue $ini 'Evidencija' 'AuditLog'

# Operacije: objekti za zalihe i kolone tabele Artikli (config.ini -> [Operacije])
$DefaultStockWh = @('MP BUDVA', 'VP BUDVA', 'MP CITY SHOP', 'VP CITY SHOP', 'MP OBJEKAT BAR', 'VP OBJEKAT BAR',
                    'MP PC PODGORICA', 'VP PC PODGORICA', 'MP RADANOVIĆI', 'VP RADANOVIĆI', 'MP STOVARIŠTE BAR',
                    'VP STOVARIŠTE BAR', 'MP SUTOMORE', 'VP TUZI', 'MP ULCINJ', 'VP ULCINJ')
$whRaw = Get-IniValue $ini 'Operacije' 'SkladistaZaliha'
$StockWarehouses = @($whRaw -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ })
if ($StockWarehouses.Count -eq 0) { $StockWarehouses = $DefaultStockWh }
$ArtColsRaw = (Get-IniValue $ini 'Operacije' 'ArtikliKolone').Trim()
$fieldRaw = (Get-IniValue $ini 'Operacije' 'PoljaPoZelji').Trim()
if (-not $fieldRaw) {
    $fieldRaw = 'SA=Proizvođač, SB=Uvoznik, SC=Zemlja porijekla, SD=Sastav, SE=Sajt primarna, SF=Sajt sekundarna, SG=Sajt tercijalna, SH=Namjena'
}
$PicSize = 600; $PicQuality = 82
[void][int]::TryParse((Get-IniValue $ini 'Operacije' 'SlikaVelicina' '600').Trim(), [ref]$PicSize)
[void][int]::TryParse((Get-IniValue $ini 'Operacije' 'SlikaKvalitet' '82').Trim(), [ref]$PicQuality)
if ($PicSize -lt 100 -or $PicSize -gt 4000) { $PicSize = 600 }
if ($PicQuality -lt 30 -or $PicQuality -gt 100) { $PicQuality = 82 }
$ArtFieldDefs = New-Object System.Collections.ArrayList
foreach ($part in ($fieldRaw -split ',')) {
    if ($part -match '^\s*(?:acField)?(S[A-J])\s*=\s*(.+?)\s*$') { [void]$ArtFieldDefs.Add(@{ Col = 'acField' + $Matches[1].ToUpper(); Label = $Matches[2] }) }
}

# Stil prozora (3.34.0): config.ini -> [Izgled] Stil = macOS (semafor dugmad i traka kao na macOS-u) ili Windows
# (klasicna naslovna traka Windowsa). Prazno = prvo pokretanje 3.34.0: prelazak na macOS izgled (tema, boja i font)
# jednom, uz upis u config.ini; poslije se postovanje izbora vidi u Podesavanja - Izgled.
$StyleRaw = (Get-IniValue $ini 'Izgled' 'Stil' '').Trim()
$StartStyle = $(if ($StyleRaw -match '^(?i)win') { 'Windows' } else { 'macOS' })
$MacMigrate = (-not $StyleRaw)
# Tema: config.ini -> [Izgled] Tema (MacSvijetla, MacTamna, Tamna, Svijetla, Ponoc, Pijesak, Ugalj, Arktik, Suma, Kafa,
# Kontrast, Magla, Lavanda; 4.2.0: Ametist, NocGrafit, Jantar, Moka, Neon, SolarTamna, Vino, SolarSvijetla, Latte, Menta,
# Breskva, Nebo); prazno = kao Windows (rezim aplikacija)
$ThemeRaw = (Get-IniValue $ini 'Izgled' 'Tema' '').Trim()
$StartTheme = switch -Regex ($ThemeRaw.ToLower()) {
    '^(moderna|cer it|cer it svijetla|cerit)$' { 'Moderna'; break }          # 3.69.0: novi izgled
    '^(modernatamna|cer it tamna)$' { 'ModernaTamna'; break }
    '^(macsvijetla|macos|mac|macos svijetla|mac svijetla|macos light)$' { 'MacSvijetla'; break }
    '^(mactamna|macos tamna|mac tamna|macos dark)$' { 'MacTamna'; break }
    '^(tamna|dark)$'         { 'Tamna'; break }
    '^(svijetla|svetla|light)$' { 'Svijetla'; break }
    '^(ponoc|ponoć|midnight)$'  { 'Ponoc'; break }
    '^(pijesak|pesak|sand)$'    { 'Pijesak'; break }
    '^(ugalj|oled|crna)$'       { 'Ugalj'; break }
    '^(arktik|nord)$'           { 'Arktik'; break }
    '^(suma|šuma|forest)$'      { 'Suma'; break }
    '^(kafa|espresso)$'         { 'Kafa'; break }
    '^(kontrast|visok kontrast)$' { 'Kontrast'; break }
    '^(magla|fog)$'             { 'Magla'; break }
    '^(lavanda|lavender)$'      { 'Lavanda'; break }
    # 4.2.0: nove osnove
    '^(ametist)$'               { 'Ametist'; break }
    '^(nocgrafit|grafit noć|grafit noc)$' { 'NocGrafit'; break }
    '^(jantar)$'                { 'Jantar'; break }
    '^(moka)$'                  { 'Moka'; break }
    '^(neon|neon noć|neon noc)$' { 'Neon'; break }
    '^(solartamna|solarna tamna)$' { 'SolarTamna'; break }
    '^(vino)$'                  { 'Vino'; break }
    '^(solarsvijetla|solarna svijetla)$' { 'SolarSvijetla'; break }
    '^(latte)$'                 { 'Latte'; break }
    '^(menta)$'                 { 'Menta'; break }
    '^(breskva)$'               { 'Breskva'; break }
    '^(nebo)$'                  { 'Nebo'; break }
    default {
        $t = $(if ($StartStyle -eq 'macOS') { 'MacTamna' } else { 'Tamna' })
        try {
            $v = Get-ItemPropertyValue -Path 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Themes\Personalize' -Name 'AppsUseLightTheme' -ErrorAction Stop
            if ([int]$v -eq 1) { $t = $(if ($StartStyle -eq 'macOS') { 'MacSvijetla' } else { 'Svijetla' }) }
        } catch { }
        $t
    }
}
# Boja (akcent), font i velicina prikaza: config.ini -> [Izgled] Akcent, Font, Velicina
$StartAccent = (Get-IniValue $ini 'Izgled' 'Akcent' '').Trim()
if (-not $StartAccent) { $StartAccent = $(if ($StartStyle -eq 'macOS') { 'MacPlava' } else { 'Cerovo' }) }
$StartFont = (Get-IniValue $ini 'Izgled' 'Font' '').Trim()
if (-not $StartFont) { $StartFont = $(if ($StartStyle -eq 'macOS') { 'macOS' } else { 'Segoe UI Variable Text, Segoe UI' }) }
# prvo pokretanje 3.34.0: macOS izgled (svijetla ili tamna prema dosadasnjoj temi), plava boja i font kao na macOS-u
if ($MacMigrate) {
    $wasDark = @('Tamna', 'Ponoc', 'Ugalj', 'Arktik', 'Suma', 'Kafa', 'Kontrast', 'MacTamna') -contains $StartTheme
    $StartTheme = $(if ($wasDark) { 'MacTamna' } else { 'MacSvijetla' })
    $StartAccent = 'MacPlava'; $StartFont = 'macOS'
    if (Update-IniFile $IniFile ([ordered]@{ 'Izgled/Stil' = 'macOS'; 'Izgled/Tema' = $StartTheme; 'Izgled/Akcent' = $StartAccent; 'Izgled/Font' = $StartFont })) {
        $ThemeRaw = $StartTheme; $StyleRaw = 'macOS'
        Add-IniNote 'Novi izgled (macOS): tema, boja i font se mijenjaju u Podešavanja - Izgled.' 'muted'
    }
}
# 3.69.0: redizajn - prvo pokretanje 3.69.0 prelazi jednom na novi izgled Cer IT (svijetli ili tamni prema dosadasnjoj temi,
# narandzasta boja, font Inter); [Izgled] Redizajn = 3.69 pamti da je prelazak uradjen, pa se izbor u Podesavanjima postuje.
$RedesignRaw = (Get-IniValue $ini 'Izgled' 'Redizajn' '').Trim()
$LookMigrated = $false
if (-not $RedesignRaw) {
    $wasDark = @('Tamna', 'Ponoc', 'Ugalj', 'Arktik', 'Suma', 'Kafa', 'Kontrast', 'MacTamna', 'ModernaTamna') -contains $StartTheme
    $StartTheme = $(if ($wasDark) { 'ModernaTamna' } else { 'Moderna' })
    $StartAccent = 'Cerovo'; $StartFont = 'macOS'
    if (Update-IniFile $IniFile ([ordered]@{ 'Izgled/Tema' = $StartTheme; 'Izgled/Akcent' = $StartAccent; 'Izgled/Font' = $StartFont; 'Izgled/Redizajn' = '3.69' })) {
        $ThemeRaw = $StartTheme; $LookMigrated = $true                         # IniSaved: upisane vrijednosti (vidi dolje)
        Add-IniNote 'Novi izgled Cer IT (svijetla i tamna tema). Ranije teme su i dalje u Podešavanja - Izgled.' 'muted'
    }
}
# 3.71.0: jedan prozor - stranice modula unutar prozora Pocetne (config.ini -> [Izgled] JedanProzor = 1 / 0; prazno = 1).
# 0 = kao 3.70 (svaki modul svoj prozor na istom mjestu). Mijenja se u Podesavanja - Izgled, vazi poslije ponovnog pokretanja.
$OneWinStart = ConvertTo-Bool (Get-IniValue $ini 'Izgled' 'JedanProzor' '1') $true
# 3.72.0: animacije i efekti (config.ini -> [Izgled] Animacije = 1 / 0, BrzinaAnimacija = BRZE / NORMALNE / SPORIJE,
# PodizanjeKartica = 1 / 0, Oznake = BEDZ / TACKA; prazno = ukljuceno, normalne, bedz)
$FxIni = @{ Anim = ConvertTo-Bool (Get-IniValue $ini 'Izgled' 'Animacije' '1') $true; Speed = (Get-IniValue $ini 'Izgled' 'BrzinaAnimacija' '').Trim().ToUpperInvariant()
            Lift = ConvertTo-Bool (Get-IniValue $ini 'Izgled' 'PodizanjeKartica' '1') $true
            Badge = (Get-IniValue $ini 'Izgled' 'Oznake' '').Trim().ToUpperInvariant(); Trans = (Get-IniValue $ini 'Izgled' 'PrelazStranica' '').Trim().ToUpperInvariant() }
if (@('ULAZ', 'KLIZANJE', 'UVECANJE', 'PRETAPANJE', 'BEZ') -notcontains $FxIni.Trans) { $FxIni.Trans = 'ULAZ' }     # 3.74.0
# 4.0.0: stil kontrola - [Izgled] Kontrole = FLUENT (Microsoftov Windows 11 Fluent, .NET 10); prazno = Cer IT
$FxIni.Ctl = $(if ((Get-IniValue $ini 'Izgled' 'Kontrole' '').Trim().ToUpperInvariant() -eq 'FLUENT') { 'FLUENT' } else { '' })
if (@('BRZE', 'NORMALNE', 'SPORIJE') -notcontains $FxIni.Speed) { $FxIni.Speed = 'NORMALNE' }
if ($FxIni.Badge -ne 'TACKA') { $FxIni.Badge = 'BEDZ' }
# 3.72.0: izgled tabela u Excelu i PDF-u (config.ini -> [Izvoz] TabelaTema, TabelaZaglavlje, TabelaRedovi, TabelaLinije, TabelaGustina (3.74.0);
# prazno = kao ranije)
$TblIni = @{ Tema = (Get-IniValue $ini 'Izvoz' 'TabelaTema' '').Trim(); Zag = (Get-IniValue $ini 'Izvoz' 'TabelaZaglavlje' '').Trim()
             Zebra = (Get-IniValue $ini 'Izvoz' 'TabelaRedovi' '').Trim(); Lin = (Get-IniValue $ini 'Izvoz' 'TabelaLinije' '').Trim()
             Gust = (Get-IniValue $ini 'Izvoz' 'TabelaGustina' '').Trim() }
# 3.71.0: vremenska prognoza na Pocetnoj (config.ini -> [Pocetna] Vrijeme = 1 / 0, prazno = 1; Grad = mjesto, prazno = Podgorica)
$WxStartOn = ConvertTo-Bool (Get-IniValue $ini 'Pocetna' 'Vrijeme' '1') $true
$WxStartCity = (Get-IniValue $ini 'Pocetna' 'Grad' '').Trim()
if (-not $WxStartCity) { $WxStartCity = 'Podgorica' }
$WxProxy = (Get-IniValue $ini 'Pocetna' 'Proxy' '').Trim()                         # 3.73.0: npr. http://proxy:8080 (prazno = sistemski / bez)
# 4.1.0: Da li ste znali? na Pocetnoj (config.ini -> [Pocetna] Zanimljivosti = 1 / 0, prazno = 1; ZanimljivostiInterval = 10 - 120 s,
# prazno = 15; ZanimljivostiBez = teme koje se ne prikazuju, kljucevi odvojeni zarezom, npr. SPORT,STRIP)
$FactStartOn = ConvertTo-Bool (Get-IniValue $ini 'Pocetna' 'Zanimljivosti' '1') $true
$FactStartSec = 15
$fsr = (Get-IniValue $ini 'Pocetna' 'ZanimljivostiInterval' '').Trim().TrimEnd('s', 'S').Trim()
if ($fsr -match '^\d{2,3}$' -and [int]$fsr -ge 10 -and [int]$fsr -le 120) { $FactStartSec = [int]$fsr }
$FactStartOff = @(((Get-IniValue $ini 'Pocetna' 'ZanimljivostiBez' '') -split '[,;]') | ForEach-Object { $_.Trim().ToUpperInvariant() } | Where-Object { $_ })
# 4.2.0: ostala podesavanja kartice Da li ste znali? - config.ini [Pocetna] Zanimljivosti<kljuc>; kljuc = @(podrazumijevano,
# ostale dozvoljene vrijednosti), '*' = slobodan tekst. Mjesto: RED = u redu sa prognozom, ISPOD / IZNAD prognoze, DNO = na dnu
# Pocetne; Sirina = % reda za karticu pored prognoze; Dopuna = sati izmedju preuzimanja (0 = pri svakom pokretanju, -1 = samo rucno)
$FactCfgDefs = [ordered]@{
    'Mjesto'  = @('RED', 'ISPOD', 'IZNAD', 'DNO')
    'Sirina'  = @('50', '40', '60')
    'Auto'    = @('1', '0')                                   # automatska smjena
    'Red'     = @('NASUMICNO', 'REDOM')                       # redoslijed
    'Pamti'   = @('1', '0')                                   # ne ponavljaj dok se ne prikazu sve (pamti vidjene)
    'Zastani' = @('1', '0')                                   # smjena stane dok je mis iznad kartice
    'Kviz'    = @('1', '0')                                   # pitanje, pa odgovor (0 = odmah odgovor)
    'Izvor'   = @('1', '0')                                   # prikazi izvor
    'Vise'    = @('1', '0')                                   # prikazi Procitaj vise
    'Prelaz'  = @('KLIZANJE', 'PRETAPANJE', 'BEZ')
    'Tekst'   = @('100', '90', '115', '130')                  # velicina teksta u %
    'Online'  = @('1', '0')                                   # dopuna sa interneta
    'Izvori'  = @('WIKIDAN,WIKIZNALI,ZBIRKA', '*')             # izvori dopune
    'Dopuna'  = @('24', '0', '6', '12', '168', '-1')
    'Url'     = @('', '*')                                    # dodatna zbirka (https adresa fajla u obliku resursi\zanimljivosti.txt)
}
$FactCfgIni = @{}
foreach ($fk in $FactCfgDefs.Keys) { $FactCfgIni[$fk] = (Get-IniValue $ini 'Pocetna' ('Zanimljivosti' + $fk) '').Trim() }
$StartZoom = 100
$zr = (Get-IniValue $ini 'Izgled' 'Velicina' '').Trim().TrimEnd('%').Trim()
if ($zr -match '^\d{2,3}$' -and [int]$zr -ge 80 -and [int]$zr -le 150) { $StartZoom = [int]$zr }
# Efekat stakla (Windows 11) i prilagodjeni logotip: config.ini -> [Izgled] Staklo (Mica / Akril / prazno), Logo (putanja slike)
$StartGlass = (Get-IniValue $ini 'Izgled' 'Staklo' '').Trim()
if (@('Mica', 'Akril') -notcontains $StartGlass) { $StartGlass = '' }
# 4.2.0: zasebna boja vrha prozora: config.ini -> [Izgled] VrhBoja (prazno = kao tema, AKCENT, #RRGGBB), VrhNijansa (10 - 100 %,
# prazno = 100), VrhPrelaz (1 = prelaz u drugu nijansu)
$StartBar = (Get-IniValue $ini 'Izgled' 'VrhBoja' '').Trim().ToUpperInvariant()
if ($StartBar -ne 'AKCENT' -and $StartBar -notmatch '^#[0-9A-F]{6}$') { $StartBar = '' }
$StartBarShade = 100
$bsr = (Get-IniValue $ini 'Izgled' 'VrhNijansa' '').Trim().TrimEnd('%').Trim()
if ($bsr -match '^\d{2,3}$' -and [int]$bsr -ge 10 -and [int]$bsr -le 100) { $StartBarShade = [int]$bsr }
$StartBarGrad = ((Get-IniValue $ini 'Izgled' 'VrhPrelaz' '').Trim() -eq '1')
$StartBarRail = ((Get-IniValue $ini 'Izgled' 'VrhMeni' '').Trim() -ne '0')            # 4.3.0: i zaglavlje bocnog menija (prazno = da)
# 4.8.2: bocni meni - sirina (180 - 420, prazno = 236) i da li je skupljen na ikone
$StartSideW = 236.0
$swr = (Get-IniValue $ini 'Izgled' 'MeniSirina' '').Trim()
if ($swr -match '^\d{3}$' -and [int]$swr -ge 180 -and [int]$swr -le 420) { $StartSideW = [double][int]$swr }
$StartSideCol = ((Get-IniValue $ini 'Izgled' 'MeniSkupljen' '').Trim() -eq '1')
$StartLogo = [Environment]::ExpandEnvironmentVariables((Get-IniValue $ini 'Izgled' 'Logo' '').Trim())
$StartIcon = [Environment]::ExpandEnvironmentVariables((Get-IniValue $ini 'Izgled' 'Ikona' '').Trim())   # .ico ('' = logotip / znak)
# putanja same aplikacije (za precicu): izvorni kod -> CerIT.ps1, izdanje -> .ps1, kompajlirano -> .exe
$AppScript = $(if ($CerAppDir) { Join-Path $CerAppDir 'CerIT.ps1' } elseif ($CerExe) { '' } elseif ($PSCommandPath) { $PSCommandPath } else { '' })
$auditFile = if ($auditRaw) { [Environment]::ExpandEnvironmentVariables($auditRaw) } else { Join-Path $cfgDir 'audit.log' }
# Prvo pokretanje poslije preimenovanja u Cer IT: dosadasnji audit log se prenese u novu fasciklu (stari ostaje)
if (-not $auditRaw -and -not (Test-Path -LiteralPath $auditFile)) {
    $legacyAudit = Join-Path $legacyDir 'audit.log'
    if (Test-Path -LiteralPath $legacyAudit) {
        try { New-Item -ItemType Directory -Path $cfgDir -Force | Out-Null; Copy-Item -LiteralPath $legacyAudit -Destination $auditFile } catch { }
    }
}

$cfg = @{
    Path     = Get-IniValue $ini 'SSMS' 'Putanja' $DefaultPath
    Server   = Get-IniValue $ini 'SQL' 'Server'
    Database = Get-IniValue $ini 'SQL' 'Baza'
}
# Vrijednosti kakve stvarno stoje u config.ini (Save-Config upisuje samo ono sto se razlikuje)
$cfgRaw = @{ Server = $cfg.Server; Database = $cfg.Database; Path = (Get-IniValue $ini 'SSMS' 'Putanja') }
# Prazna polja se dopunjavaju iz starog config.json (v1/v2); u config.ini se upisuju pri prvom cuvanju.
if ((-not $cfg.Server -or -not $cfg.Database -or -not $cfgRaw.Path) -and (Test-Path -LiteralPath $oldJson)) {
    try {
        $j = Get-Content -LiteralPath $oldJson -Raw | ConvertFrom-Json
        if (-not $cfg.Server   -and $j.Server)   { $cfg.Server   = [string]$j.Server }
        if (-not $cfg.Database -and $j.Database) { $cfg.Database = [string]$j.Database }
        if (-not $cfgRaw.Path  -and $j.Path)     { $cfg.Path     = [string]$j.Path }
    } catch { }
}

# DOMEN\korisnik se razdvaja na domen i ime. korisnik@domen.local (UPN) se salje cijeli kao ime,
# sa domenom = null - Windows API to prihvata.
$LoginDomain = $null
$LoginName   = $LoginUser
if ($LoginUser -match '^(?<d>[^\\]+)\\(?<u>.+)$') { $LoginDomain = $Matches.d; $LoginName = $Matches.u }

# ---------- Lozinka (Windows DPAPI, CurrentUser) ----------
# Desifrovati moze samo isti Windows korisnik na istom racunaru. Dodatna "entropija" vezuje zapis za ovu aplikaciju.
$PassEntropy       = [System.Text.Encoding]::UTF8.GetBytes('CEROVO.CerIT')
$PassEntropyLegacy = [System.Text.Encoding]::UTF8.GetBytes('CEROVO.SSMS-NetOnly')    # lozinke sacuvane prije preimenovanja
$PassLegacy = $false
function Protect-Password([string]$plain) {
    $enc = [System.Security.Cryptography.ProtectedData]::Protect(
               [System.Text.Encoding]::UTF8.GetBytes($plain), $PassEntropy,
               [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
    return [Convert]::ToBase64String($enc)
}
function Unprotect-Password([string]$b64) {
    foreach ($ent in @($PassEntropy, $PassEntropyLegacy)) {
        try {
            $dec = [System.Security.Cryptography.ProtectedData]::Unprotect(
                       [Convert]::FromBase64String($b64), $ent,
                       [System.Security.Cryptography.DataProtectionScope]::CurrentUser)
            if (-not [object]::ReferenceEquals($ent, $PassEntropy)) { $script:PassLegacy = $true }
            return [System.Text.Encoding]::UTF8.GetString($dec)
        }
        catch { }
    }
    return $null
}

$StartPass = ''
$plainIni  = Get-IniValue $ini 'Prijava' 'Lozinka'
$encIni    = Get-IniValue $ini 'Prijava' 'LozinkaSifrovana'
if ($plainIni) {
    # Obicna lozinka u config.ini -> sifruj je i obrisi obican tekst
    $StartPass = $plainIni
    $ok = $false
    try { $ok = Update-IniFile $IniFile ([ordered]@{ 'Prijava/LozinkaSifrovana' = (Protect-Password $plainIni); 'Prijava/Lozinka' = '' }) } catch { }
    if ($ok) { Add-IniNote 'Lozinka iz config.ini je šifrovana i obrisana kao običan tekst.' 'ok' }
    else     { Add-IniNote 'PAŽNJA: lozinka je u config.ini kao običan tekst, a šifrovana verzija ne može da se upiše (fajl je zaštićen od upisa?).' 'err' }
}
elseif ($encIni) {
    $dec = Unprotect-Password $encIni
    if ($null -ne $dec) {
        $StartPass = $dec
        # lozinka sacuvana starom verzijom (SSMS-NetOnly) -> presifruj je za Cer IT
        if ($PassLegacy) { try { [void](Update-IniFile $IniFile ([ordered]@{ 'Prijava/LozinkaSifrovana' = (Protect-Password $dec) })) } catch { } }
    }
    else { Add-IniNote 'Sačuvana lozinka ne može da se dešifruje (drugi Windows korisnik ili računar). Unesi je ponovo.' 'err' }
}

# ---------- 3.47.0: nacin prijave - Windows (nalog iz config.ini, netonly) ili SQL Server (korisnik + lozinka SQL logina) ----------
# config.ini [Prijava]: Autentifikacija = Windows | SQL (zadnji izabran), SqlNalog = zadnje korisnicko ime za SQL prijavu,
# SqlLozinkaSifrovana = lozinka SQL logina (DPAPI, samo uz "Zapamti lozinku"). Windows nalog ostaje u $WinAccount;
# $LoginUser / $LoginName / $LoginDomain su nalog sa kojim se trenutno radi (poslije SQL prijave = SQL login).
$WinAccount     = $LoginUser
$WinLoginName   = $LoginName
$WinLoginDomain = $LoginDomain
$AuthIni    = $(if ((Get-IniValue $ini 'Prijava' 'Autentifikacija' 'Windows').Trim() -match '^(?i)sql') { 'SQL' } else { 'Windows' })
$SqlUserIni = (Get-IniValue $ini 'Prijava' 'SqlNalog' '').Trim()
$StartSqlPass = ''
$encSqlIni = Get-IniValue $ini 'Prijava' 'SqlLozinkaSifrovana'
if ($encSqlIni) {
    $dec = Unprotect-Password $encSqlIni
    if ($null -ne $dec) { $StartSqlPass = $dec }
    else { Add-IniNote 'Sačuvana lozinka SQL prijave ne može da se dešifruje (drugi Windows korisnik ili računar). Unesi je ponovo.' 'err' }
}
# Kredencijali za konekciju (prosljedjuju se i u pozadinske runspace-ove): Sql = SQL prijava (User ID + lozinka iz polja),
# inace Windows nalog (NEW_CREDENTIALS impersonacija + Integrated Security)
function Get-CerAuth {
    # 3.49.0: Uid = povezani korisnik Pantheona (Sifarnici - SQL prijave) - upisuje se u SESSION_CONTEXT svake konekcije
    $uid = $(if ($state.CerUidSrc -eq 'veza' -and $state.CerUid) { [int]$state.CerUid } else { $null })
    if ($state.AuthMode -eq 'SQL') { return @{ Sql = $true; User = [string]$state.SqlUser; Name = $null; Domain = $null; Uid = $uid } }
    return @{ Sql = $false; User = $null; Name = $WinLoginName; Domain = $WinLoginDomain; Uid = $uid }
}
# povezani korisnik Pantheona u SESSION_CONTEXT konekcije (Use-Sql); greska se preskace (npr. stariji SQL Server)
function Set-CerSessionUser($conn, $auth) {
    if ($null -eq $auth -or -not $auth.Uid) { return }
    try {
        $sc = $conn.CreateCommand()
        $sc.CommandText = "EXEC sys.sp_set_session_context @key = N'CerIT.Korisnik', @value = @v;"
        [void]$sc.Parameters.AddWithValue('@v', [int]$auth.Uid)
        [void]$sc.ExecuteNonQuery()
    } catch { }
}

# Zajednicko stanje (hashtable je bezbedan za menjanje iz event handlera)
$state = @{
    Path     = $cfg.Path
    Conn     = $null     # konekcija prozora Sesije
    Table    = $null
    Targets  = $null
    Res      = $null
    Anchor   = -1
    Least    = $false    # filter "Najmanje aktivni" ukljucen
    SortMode = ''        # 'default' ili 'least' (da filteri ne brisu sortiranje klikom na zaglavlje)
    Busy     = $false    # privremeno gasi automatsko filtriranje dok se menjaju kontrole
    UserCpu  = @{}
    UserIdle = @{}
    SMaster  = $null     # glavna kvacica u zaglavlju tabele Sesije
    AutoInstalled = $null    # automatska odjava: $null = nije ucitano, $false = nije instalirana / greska, $true = radi
    AutoSrv     = $null      # stanje sa servera: glavni prekidac, minuti, period, job, brojevi
    AutoEnabled = @{}        # loginovi (mala slova) kojima je ukljucena
    AutoLog     = $null      # zadnje automatske odjave (za tooltip)
    AutoDs      = $null
    AutoErr     = $null
    AutoArgs    = $null
    AutoRes     = $null
    AutoClick   = $null      # red na cijoj je celiji Auto-odjava kliknuto
    WTable   = $null     # prozor Negativne zalihe
    WConn    = $null
    WTargets = $null
    WNew     = $null
    WBusy    = $false
    WMaster  = $null
    WAffected = 0
    ATable   = $null     # prozor Automatska odjava (Pantheon)
    AConn    = $null
    ATargets = $null
    AVal     = $null
    ABusy    = $false
    AMaster  = $null
    AAffected = 0
    LTable   = $null     # kartica Serverske odjave danas
    LConn    = $null
    Theme    = $StartTheme       # osnova teme: kljuc iz $ThemeBases (04-Teme.ps1)
    Accent   = $StartAccent      # boja (akcent)
    FontName = $StartFont        # font svih prozora ('macOS' = ugradjeni Inter / SF Pro)
    WinStyle = $StartStyle       # stil prozora: macOS (semafor dugmad) / Windows (klasicna naslovna traka)
    StartDone = $false; StartShown = 0.0; WinTimes = (New-Object System.Collections.ArrayList)      # dnevnik pokretanja
    MacFontFamily = $null; FontTried = $false; FontDir = $null      # ugradjeni font (raspakovan u %LOCALAPPDATA%)
    Zoom     = $StartZoom        # velicina prikaza u %
    Glass    = $StartGlass       # efekat stakla: '' / Mica / Akril
    BarColor = $StartBar; BarShade = $StartBarShade; BarGrad = $StartBarGrad; BarRail = $StartBarRail      # 4.2.0: vrh prozora ('' = kao tema / AKCENT / #RRGGBB, %, prelaz); 4.3.0: i zaglavlje menija
    SideW    = $StartSideW; SideCol = $StartSideCol      # 4.8.2: bocni meni - sirina i skupljen na ikone
    LogoPath = $StartLogo        # prilagodjeni logotip ('' = znak Cer IT)
    LogoImage = $null            # ucitana slika prilagodjenog logotipa
    IconPath = $StartIcon        # ikonica aplikacije (.ico; '' = logotip / znak Cer IT)
    IconImage = $null            # ucitana ikonica
    GlassFailed = $false         # Windows nije prihvatio efekat stakla
    GlassOn  = @{}               # prozori (hwnd) na kojima je efekat stakla ukljucen
    LookSync = $false
    AppClosing = $false          # aplikacija se zatvara -> prozori se stvarno zatvaraju (inace se samo sakrivaju)
    LoginErr   = ''              # poruka zadnje neuspjele provjere prijave
    LoggedIn   = $false          # prijavljen (Launcher je pocetna tacka modula)
    OArgs  = $null; ORes = $null; Pick = $null       # modul Operacije: upit, rezultat, prozor za izbor
    OWConn = $null; OAConn = $null; ODConn = $null; OOConn = $null    # konekcija iz koje je ucitana tabela stranice
    OAExtra = ''; ODExtra = ''; OOExtra = ''; ODCdName = ''
    OACols = $null; OAColsTable = $null; OAColsBulk = $false; OAColsClosed = 0     # Artikli: kolone i izbor kolona
    Doc = $null; DocOpen = $null                                                   # prozor dokumenta (dvoklik na racun / narudzbenicu)
    Art = $null; ArtOpen = $null; OSqlBusy = $false; OSqlUserRun = $false; OSqlQuietRun = $false; OSqlCtl = $null                                # prozor artikla; upit u pozadini u toku
    Toasts = (New-Object System.Collections.ArrayList)                             # otvorena obavjestenja
    OPConn = $null; OPFmt = $null; OPFolder = $null; PicStop = $false; LoaderHold = $false   # sekcija Slike
    ORConn = $null; ORepLoaded = $false; RepSet = $null; RepDlg = $null; RepOpen = $null    # sekcija Izvjestaji
    RepPick = $null; RepTypeSel = ''                                               # izbor tipa, filter po tipu
    MailDlg = $null                                                                # prozor "Posalji na e-mail"
    ODCols = $null; ODColsTable = $null; ODColsBulk = $false; ODColsClosed = 0; ODProizvodiLoaded = $false   # Dokumenti: kolone
    ODTypes = $null; ODTypesNamesKey = $null; ODPopClosed = 0; ODTypesBulk = $false    # Racuni: lista vrsta (izbor)
    KSec = @(); KCur = 0; KBusy = $false; KTimer = $null; KColsClosed = 0                # Sifarnici
    KRec = $null; KOpen = $null; KLists = @{}                                       # Sifarnici: prozor stavke, liste za izbor
    Company = $null; Prn = $null; PrnDlg = $null; PrnCompDb = $null; Firma = $null  # kompanija (rezervno zaglavlje), PDF / stampa
    Sig = $null                                                                    # potpis u mejlovima (prozor)
    ODIdents = $null; ODAutoCols = $null                                           # Dokumenti: pretraga po identima
    DocTypes = $null; DocTypesKey = $null                         # nazivi vrsta iz tPA_SetDocType (server|baza)
    ExportDir  = ''              # zadnja fascikla izvoza u Excel (u ovom pokretanju)
    DlgResult = $false
    SavedPass   = $(if ($AuthIni -eq 'SQL') { $StartSqlPass } else { $StartPass })   # sacuvana lozinka izabranog nacina prijave ('' = nije)
    PassFromIni = [bool]$(if ($AuthIni -eq 'SQL') { $StartSqlPass } else { $StartPass })  # lozinka u polju je iz config.ini -> "Prikazi lozinku" zakljucano
    SavedPassWin = $StartPass; SavedPassSql = $StartSqlPass   # 3.47.0: sacuvane lozinke po nacinu prijave
    AuthSel  = $AuthIni                  # 3.47.0: nacin prijave izabran na prozoru Prijava (Windows / SQL)
    AuthMode = 'Windows'                 # nacin sa kojim se radi (postavi se pri prijavi)
    CerUid = $null; CerUidSrc = ''; CerUidName = ''   # 3.49.0: korisnik Pantheona za evidenciju izmjena (veza / prijava)
    SqlUser  = $SqlUserIni               # SQL login (SQL prijava)
    IniSaved = @{                        # vrijednosti kakve su upisane u config.ini (upisuje se samo promjena)
        'Prijava/Autentifikacija' = $AuthIni; 'Prijava/SqlNalog' = $SqlUserIni           # 3.47.0
        'SQL/Server'   = $cfgRaw.Server
        'SQL/Baza'     = $cfgRaw.Database
        'SSMS/Putanja' = $cfgRaw.Path
        'Izgled/Tema'  = $ThemeRaw
        'Izgled/Akcent' = $(if (($MacMigrate -and $StyleRaw) -or $LookMigrated) { $StartAccent } else { (Get-IniValue $ini 'Izgled' 'Akcent' '').Trim() })
        'Izgled/Font' = $(if (($MacMigrate -and $StyleRaw) -or $LookMigrated) { $StartFont } else { (Get-IniValue $ini 'Izgled' 'Font' '').Trim() })
        'Izgled/Stil' = $StyleRaw
        'Izgled/Velicina' = (Get-IniValue $ini 'Izgled' 'Velicina' '').Trim()
        'Izgled/Staklo' = (Get-IniValue $ini 'Izgled' 'Staklo' '').Trim()
        'Izgled/MeniSirina' = (Get-IniValue $ini 'Izgled' 'MeniSirina' '').Trim(); 'Izgled/MeniSkupljen' = (Get-IniValue $ini 'Izgled' 'MeniSkupljen' '').Trim()      # 4.8.2
        'Izgled/VrhBoja' = (Get-IniValue $ini 'Izgled' 'VrhBoja' '').Trim(); 'Izgled/VrhNijansa' = (Get-IniValue $ini 'Izgled' 'VrhNijansa' '').Trim(); 'Izgled/VrhPrelaz' = (Get-IniValue $ini 'Izgled' 'VrhPrelaz' '').Trim(); 'Izgled/VrhMeni' = (Get-IniValue $ini 'Izgled' 'VrhMeni' '').Trim()     # 4.2.0 / 4.3.0
        'Izgled/Prozori' = (Get-IniValue $ini 'Izgled' 'Prozori' '').Trim()
        'Izgled/JedanProzor' = (Get-IniValue $ini 'Izgled' 'JedanProzor' '').Trim()     # 3.71.0
        'Pocetna/Vrijeme' = (Get-IniValue $ini 'Pocetna' 'Vrijeme' '').Trim()            # 3.71.0
        'Izgled/Animacije' = (Get-IniValue $ini 'Izgled' 'Animacije' '').Trim(); 'Izgled/BrzinaAnimacija' = (Get-IniValue $ini 'Izgled' 'BrzinaAnimacija' '').Trim()     # 3.72.0
        'Izgled/SjajPolja' = (Get-IniValue $ini 'Izgled' 'SjajPolja' '').Trim(); 'Izgled/PodizanjeKartica' = (Get-IniValue $ini 'Izgled' 'PodizanjeKartica' '').Trim()
        'Izgled/Oznake' = (Get-IniValue $ini 'Izgled' 'Oznake' '').Trim(); 'Izgled/PrelazStranica' = (Get-IniValue $ini 'Izgled' 'PrelazStranica' '').Trim()
        'Izgled/Kontrole' = (Get-IniValue $ini 'Izgled' 'Kontrole' '').Trim()     # 4.0.0
        'Pocetna/Grad' = (Get-IniValue $ini 'Pocetna' 'Grad' '').Trim()
        'Pocetna/Zanimljivosti' = (Get-IniValue $ini 'Pocetna' 'Zanimljivosti' '').Trim(); 'Pocetna/ZanimljivostiInterval' = (Get-IniValue $ini 'Pocetna' 'ZanimljivostiInterval' '').Trim()     # 4.1.0
        'Pocetna/ZanimljivostiBez' = (Get-IniValue $ini 'Pocetna' 'ZanimljivostiBez' '').Trim()
        'Azuriranje/FolderIzdanja' = (Get-IniValue $ini 'Azuriranje' 'FolderIzdanja' '').Trim()
        'Izgled/Logo' = (Get-IniValue $ini 'Izgled' 'Logo' '').Trim()
        'Izgled/Ikona' = (Get-IniValue $ini 'Izgled' 'Ikona' '').Trim()
        'Podaci/Folder' = (Get-IniValue $ini 'Podaci' 'Folder' '').Trim()
        'Operacije/ArtikliKolone' = $ArtColsRaw
        'Operacije/ArtikliSlika' = (Get-IniValue $ini 'Operacije' 'ArtikliSlika').Trim()
        'Operacije/ArtikliObjekti' = (Get-IniValue $ini 'Operacije' 'ArtikliObjekti').Trim()
        'Izvoz/SlikaPx' = (Get-IniValue $ini 'Izvoz' 'SlikaPx').Trim()
        'Izvoz/TabelaTema' = $TblIni.Tema; 'Izvoz/TabelaZaglavlje' = $TblIni.Zag; 'Izvoz/TabelaRedovi' = $TblIni.Zebra; 'Izvoz/TabelaLinije' = $TblIni.Lin; 'Izvoz/TabelaGustina' = $TblIni.Gust     # 3.72.0 / 3.74.0
        'Operacije/DokumentiKolone' = (Get-IniValue $ini 'Operacije' 'DokumentiKolone').Trim()
        'Operacije/DokumentiPeriod' = (Get-IniValue $ini 'Operacije' 'DokumentiPeriod').Trim()
        'Operacije/NarudzbenicePeriod' = (Get-IniValue $ini 'Operacije' 'NarudzbenicePeriod').Trim()          # 3.56.0
        'Operacije/AkcijePeriod' = (Get-IniValue $ini 'Operacije' 'AkcijePeriod').Trim()                # 3.56.0: do sada se upisivalo, ali nije citalo pri pokretanju
        'Operacije/AkcijePrikaz' = (Get-IniValue $ini 'Operacije' 'AkcijePrikaz').Trim()
        'Operacije/LogoviPeriod' = (Get-IniValue $ini 'Operacije' 'LogoviPeriod').Trim()
        'Operacije/LogoviVrste' = (Get-IniValue $ini 'Operacije' 'LogoviVrste').Trim()
        'Operacije/EmailPrimaoci' = (Get-IniValue $ini 'Operacije' 'EmailPrimaoci').Trim()
        'Operacije/EmailCc' = (Get-IniValue $ini 'Operacije' 'EmailCc').Trim()
        'Operacije/EmailBcc' = (Get-IniValue $ini 'Operacije' 'EmailBcc').Trim()
        'Sifarnici/KorisniciKolone' = (Get-IniValue $ini 'Sifarnici' 'KorisniciKolone').Trim()
        'Kompanija/Naziv' = (Get-IniValue $ini 'Kompanija' 'Naziv').Trim()
        'Kompanija/ZaglavljeLijevo' = (Get-IniValue $ini 'Kompanija' 'ZaglavljeLijevo').Trim()
        'Kompanija/ZaglavljeDesno' = (Get-IniValue $ini 'Kompanija' 'ZaglavljeDesno').Trim()
        'Kompanija/Logo' = (Get-IniValue $ini 'Kompanija' 'Logo').Trim()
        'Kompanija/PdfFolder' = (Get-IniValue $ini 'Kompanija' 'PdfFolder').Trim()
        'Ispis/Nacrti' = (Get-IniValue $ini 'Ispis' 'Nacrti' '').Trim()                                   # 4.3.0: nacrt izgleda po vrsti dokumenta
        'Sifarnici/ObjektiKolone' = (Get-IniValue $ini 'Sifarnici' 'ObjektiKolone').Trim()
        'Sifarnici/KupciKolone' = (Get-IniValue $ini 'Sifarnici' 'KupciKolone').Trim()
    }
}

# ---------- Pretraga (3.39.0): ponasanje polja pretrage u traci - config.ini [Pretraga], Podesavanja - Pretraga ----------
# kljuc = @(podrazumijevano, ostale dozvoljene vrijednosti); '1'/'0' = ukljuceno / iskljuceno
$GsCfgDefs = [ordered]@{
    'Sirina'            = @('420', '320', '520')               # sirina polja u traci (px)
    'Sirenje'           = @('1', '0')                          # polje se prosiri kad se klikne
    'SirenjePx'         = @('100', '60', '160', '220')         # za koliko se prosiri (px)
    'Animacija'         = @('1', '0')                          # animacije (sirenje, zatamnjenje, lista)
    'AnimacijaMs'       = @('170', '120', '260', '400')        # trajanje animacije (ms)
    'Zatamnjenje'       = @('1', '0')                          # zatamnjenje prozora dok je pretraga aktivna
    'ZatamnjenjeJacina' = @('100', '60', '160', '220')         # jacina zatamnjenja (% osnovne)
    'Prsten'            = @('1', '0')                          # prsten fokusa oko polja
    'Sjenka'            = @('1', '0')                          # sjenka ispod polja
    'CtrlK'             = @('1', '0')                          # precica Ctrl+K
    'OznakaCtrlK'       = @('1', '0')                          # oznaka "Ctrl K" u praznom polju
    'Baza'              = @('1', '0')                          # ponuda pretrage artikala i dokumenata u bazi
    'Kasnjenje'         = @('140', '0', '80', '250', '400')    # cekanje poslije kucanja prije pretrage (ms)
    'Rezultata'         = @('0', '3', '5', '8', '12')          # najvise rezultata po grupi (0 = kao u grupi)
    'Lista'             = @('520', '360', '700')               # najveca visina liste rezultata (px)
    'ListaAnimacija'    = @('Bez', 'Postepeno', 'Klizanje')    # pojavljivanje liste rezultata
}
foreach ($gk in $GsCfgDefs.Keys) { $state.IniSaved["Pretraga/$gk"] = (Get-IniValue $ini 'Pretraga' $gk).Trim() }
foreach ($fk in $FactCfgDefs.Keys) { $state.IniSaved["Pocetna/Zanimljivosti$fk"] = $FactCfgIni[$fk] }      # 4.2.0
# vrijednosti za upotrebu: '1'/'0' -> bool, broj -> int; nepoznata vrijednost -> podrazumijevana
function Get-CerGsCfg {
    $c = @{}
    foreach ($k in $GsCfgDefs.Keys) {
        $al = @($GsCfgDefs[$k]); $v = [string]$state.IniSaved["Pretraga/$k"]
        $hit = @($al | Where-Object { $_ -eq $v } | Select-Object -First 1)
        if ($hit.Count -eq 0) { $hit = @($al | Where-Object { $_ -ieq $v } | Select-Object -First 1) }
        $v = $(if ($hit.Count) { [string]$hit[0] } else { [string]$al[0] })
        if ($al.Count -eq 2 -and $al[0] -eq '1' -and $al[1] -eq '0') { $c[$k] = ($v -eq '1') }
        elseif ($v -match '^\d+$') { $c[$k] = [int]$v }
        else { $c[$k] = $v }
    }
    return $c
}
$state.GsCfg = Get-CerGsCfg

# ---------- Logotipi (ugradjeni u skriptu kao base64, pa je sve u jednom fajlu/exe-u) ----------
$B64_LOGO_DARK   = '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'     # beli logo na tamnoj pozadini (glavni prozor)
$B64_LOGO_ORANGE = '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'   # sivi logo na narandzastoj pozadini (prozori Sesije i Negativne zalihe)
$B64_ICON        = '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'        # ikona aplikacije

function ConvertFrom-B64Bitmap($b64) {
    $bmp = New-Object System.Windows.Media.Imaging.BitmapImage
    $bmp.BeginInit()
    $bmp.StreamSource = [System.IO.MemoryStream]::new([Convert]::FromBase64String($b64))
    $bmp.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
    $bmp.EndInit()
    $bmp.Freeze()
    return $bmp
}

$logoDark = $null; $logoOrange = $null; $appIcon = $null
try { $logoDark   = ConvertFrom-B64Bitmap $B64_LOGO_DARK }   catch { }
try { $logoOrange = ConvertFrom-B64Bitmap $B64_LOGO_ORANGE } catch { }
try { $appIcon    = ConvertFrom-B64Bitmap $B64_ICON }        catch { }

# Znak Cer IT: zaobljen kvadrat u narandzastom prelivu sa blagim sjajem, "C" i kursor (komandna linija), nacrtan u kodu.
# Isti crtez je u stilu BrandLogo (styles.xaml) - mijenjati oba zajedno.
function New-BrandIcon([int]$px = 64) {
    $dv = New-Object System.Windows.Media.DrawingVisual
    $dc = $dv.RenderOpen()
    $dc.PushTransform([System.Windows.Media.ScaleTransform]::new(($px / 34.0), ($px / 34.0)))
    $g = [System.Windows.Media.LinearGradientBrush]::new()
    $g.StartPoint = [System.Windows.Point]::new(0, 0); $g.EndPoint = [System.Windows.Point]::new(1, 1)
    foreach ($st in @(@('#FFB547', 0.0), @('#F7931D', 0.5), @('#E8590C', 1.0))) {
        $g.GradientStops.Add([System.Windows.Media.GradientStop]::new(([System.Windows.Media.ColorConverter]::ConvertFromString($st[0])), $st[1]))
    }
    $rect = [System.Windows.Rect]::new(0, 0, 34, 34)
    $dc.DrawRoundedRectangle($g, $null, $rect, 9, 9)
    $gl = [System.Windows.Media.LinearGradientBrush]::new()
    $gl.StartPoint = [System.Windows.Point]::new(0, 0); $gl.EndPoint = [System.Windows.Point]::new(0, 1)
    $gl.GradientStops.Add([System.Windows.Media.GradientStop]::new([System.Windows.Media.Color]::FromArgb(56, 255, 255, 255), 0.0))
    $gl.GradientStops.Add([System.Windows.Media.GradientStop]::new([System.Windows.Media.Color]::FromArgb(0, 255, 255, 255), 0.55))
    $dc.DrawRoundedRectangle($gl, $null, $rect, 9, 9)
    $pen = [System.Windows.Media.Pen]::new([System.Windows.Media.Brushes]::White, 3.4)
    $pen.StartLineCap = 'Round'; $pen.EndLineCap = 'Round'
    $dc.DrawGeometry($null, $pen, [System.Windows.Media.Geometry]::Parse('M 18.63,12.37 A 5.7,5.7 0 1 0 18.63,20.43'))
    $dc.DrawRoundedRectangle([System.Windows.Media.Brushes]::White, $null, [System.Windows.Rect]::new(20.9, 22.6, 6.1, 3.0), 1.5, 1.5)
    $dc.Pop(); $dc.Close()
    $bmp = [System.Windows.Media.Imaging.RenderTargetBitmap]::new($px, $px, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $bmp.Render($dv)
    $bmp.Freeze()
    return $bmp
}
# Prilagodjeni logotip (slika) ili $null
function Read-AppLogo([string]$path) {
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return $null }
    try {
        $bi = [System.Windows.Media.Imaging.BitmapImage]::new()
        $bi.BeginInit()
        $bi.CacheOption = [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad
        $bi.CreateOptions = [System.Windows.Media.Imaging.BitmapCreateOptions]::IgnoreImageCache
        $bi.UriSource = [Uri]::new($path)
        $bi.EndInit(); $bi.Freeze()
        return $bi
    } catch { return $null }
}
# Ikona prozora: prilagodjeni logotip ili znak Cer IT
# ---------- Ikonica aplikacije (.exe, prozori, precica) ----------
# ICO: velicine 16-128 kao BGRA bitmapa (najbolje ih podrzava kompajler .exe-a), 256 kao PNG.
# $entries: lista @{ Size; Bgra = byte[] (redovi odozgo nadolje, alfa nije premnozena) } ili @{ Size; Png = byte[] }
function ConvertTo-IcoBytes($entries) {
    $blobs = New-Object 'System.Collections.Generic.List[byte[]]'
    $sizes = New-Object 'System.Collections.Generic.List[int]'
    foreach ($e in $entries) {
        $n = [int]$e.Size
        if ($e.Png) { $blobs.Add([byte[]]$e.Png); $sizes.Add($n); continue }
        $maskRow = [int]([Math]::Floor(($n + 31) / 32) * 4)
        $b = [IO.MemoryStream]::new(); $w = [IO.BinaryWriter]::new($b)
        $w.Write([int]40); $w.Write([int]$n); $w.Write([int]($n * 2)); $w.Write([int16]1); $w.Write([int16]32)
        $w.Write([int]0); $w.Write([int]($n * $n * 4 + $maskRow * $n)); $w.Write([int]0); $w.Write([int]0); $w.Write([int]0); $w.Write([int]0)
        for ($y = $n - 1; $y -ge 0; $y--) { $w.Write([byte[]]$e.Bgra, [int]($y * $n * 4), [int]($n * 4)) }   # DIB: odozdo nagore
        $w.Write((New-Object 'byte[]' ($maskRow * $n)))                                                       # AND maska (providnost je u alfi)
        $w.Flush()
        $blobs.Add($b.ToArray()); $sizes.Add($n)
    }
    $ms = [IO.MemoryStream]::new(); $o = [IO.BinaryWriter]::new($ms)
    $o.Write([int16]0); $o.Write([int16]1); $o.Write([int16]$blobs.Count)
    $off = 6 + 16 * $blobs.Count
    for ($i = 0; $i -lt $blobs.Count; $i++) {
        $n = $sizes[$i]
        $o.Write([byte]($n % 256)); $o.Write([byte]($n % 256)); $o.Write([byte]0); $o.Write([byte]0)
        $o.Write([int16]1); $o.Write([int16]32); $o.Write([int]$blobs[$i].Length); $o.Write([int]$off)
        $off += $blobs[$i].Length
    }
    foreach ($bl in $blobs) { $o.Write($bl) }
    $o.Flush()
    return , $ms.ToArray()
}
# Slika -> kvadrat n x n (centrirano, razmjera ostaje, providna pozadina)
function Get-IconBitmap($src, [int]$n) {
    $dv = [System.Windows.Media.DrawingVisual]::new()
    [System.Windows.Media.RenderOptions]::SetBitmapScalingMode($dv, [System.Windows.Media.BitmapScalingMode]::HighQuality)
    $dc = $dv.RenderOpen()
    $pw = [double][Math]::Max(1, $src.PixelWidth); $ph = [double][Math]::Max(1, $src.PixelHeight)
    $k = [Math]::Min($n / $pw, $n / $ph)
    $w = $pw * $k; $h = $ph * $k
    $dc.DrawImage($src, [System.Windows.Rect]::new(($n - $w) / 2, ($n - $h) / 2, $w, $h))
    $dc.Close()
    $rtb = [System.Windows.Media.Imaging.RenderTargetBitmap]::new($n, $n, 96, 96, [System.Windows.Media.PixelFormats]::Pbgra32)
    $rtb.Render($dv)
    return $rtb
}
function New-CerIcoBytes($src) {
    $entries = New-Object System.Collections.ArrayList
    foreach ($n in @(16, 20, 24, 32, 40, 48, 64, 128)) {
        $conv = [System.Windows.Media.Imaging.FormatConvertedBitmap]::new((Get-IconBitmap $src $n), [System.Windows.Media.PixelFormats]::Bgra32, $null, 0)
        $buf = New-Object 'byte[]' ($n * $n * 4)
        $conv.CopyPixels($buf, $n * 4, 0)
        [void]$entries.Add(@{ Size = $n; Bgra = $buf })
    }
    $enc = [System.Windows.Media.Imaging.PngBitmapEncoder]::new()
    $enc.Frames.Add([System.Windows.Media.Imaging.BitmapFrame]::Create((Get-IconBitmap $src 256)))
    $ms = [IO.MemoryStream]::new(); $enc.Save($ms)
    [void]$entries.Add(@{ Size = 256; Png = $ms.ToArray() })
    return , (ConvertTo-IcoBytes $entries)
}
# Ikonica iz .ico fajla (najveca slika) ili $null
function Read-AppIconFile([string]$path) {
    if (-not $path -or -not (Test-Path -LiteralPath $path)) { return $null }
    try {
        $dec = [System.Windows.Media.Imaging.BitmapDecoder]::Create([Uri]::new($path), [System.Windows.Media.Imaging.BitmapCreateOptions]::IgnoreImageCache, [System.Windows.Media.Imaging.BitmapCacheOption]::OnLoad)
        $fr = @($dec.Frames | Sort-Object { $_.PixelWidth } -Descending)[0]
        $fr.Freeze()
        return $fr
    } catch { return $null }
}
# Ikona prozora: ikonica aplikacije, prilagodjeni logotip ili znak Cer IT
function Get-AppIcon {
    if ($state.IconImage) { return $state.IconImage }
    if ($state.LogoImage) { return $state.LogoImage }
    try { return (New-BrandIcon 64) } catch { return $appIcon }
}
$state.LogoImage = Read-AppLogo $state.LogoPath
$state.IconImage = Read-AppIconFile $state.IconPath
try { $ic = Get-AppIcon; if ($ic) { $appIcon = $ic } } catch { }
