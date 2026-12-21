@echo off
rem Cer IT - slanje izvornog koda na GitHub (github.com/sinisabecic/cerit). Stoji u folderu CerIT, pored Build.bat.
rem Prvo pokretanje: pravi Git repozitorij u ovom folderu (fajlovi se ne mijenjaju). Treba Git for Windows.
rem GitHub dobija tacno ono sto je u ovom folderu, bez onoga iz .gitignore (config.ini, Posalji-Izvjestaje.ini, dist, Skripte...).
rem Prije slanja provjerava da u izmjenama nema internih IP adresa, mejl adresa i lozinki.
setlocal
pushd "%~dp0"
powershell.exe -NoProfile -ExecutionPolicy Bypass -Command "$f='%~f0'; $t=[IO.File]::ReadAllText($f,[Text.Encoding]::UTF8); iex $t.Substring($t.IndexOf('#'+'#PS'))"
set RC=%errorlevel%
popd
echo.
pause
exit /b %RC%

##PS - ispod je PowerShell (Windows PowerShell 5.1); pokrece ga red "powershell.exe" iznad
$ErrorActionPreference = 'Continue'
$Repo   = 'https://github.com/sinisabecic/cerit.git'
$Branch = 'main'
$Root   = Split-Path -Parent $f
try { [Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false) } catch { }

function Say([string]$t, [string]$c = 'Gray') { Write-Host $t -ForegroundColor $c }
function Stop-Push([string]$t) { Say ''; Say $t 'Red'; exit 1 }
# git sa izlazom kao tekst (i greske); kod izlaza u $script:GitRc
function Invoke-Git {
    $o = & git.exe -c core.quotepath=false @args 2>&1 | ForEach-Object { "$_" }
    $script:GitRc = $LASTEXITCODE
    $o
}

Say '=== Cer IT -> GitHub (sinisabecic/cerit) ===' 'Cyan'
if (-not (Get-Command git.exe -ErrorAction SilentlyContinue)) {
    Say 'Git nije instaliran na ovom računaru.' 'Yellow'
    if (Get-Command winget.exe -ErrorAction SilentlyContinue) {
        $a = Read-Host 'Da ga instaliram sada (winget, Git for Windows)? (D/N)'
        if ($a -match '^\s*[dDyY]') {
            & winget.exe install --id Git.Git -e --source winget
            Stop-Push 'Kad se instalacija završi, zatvori ovaj prozor i pokreni skriptu ponovo.'
        }
    }
    Stop-Push 'Instaliraj Git for Windows (https://git-scm.com/download/win), pa pokreni skriptu ponovo.'
}
Set-Location -LiteralPath $Root
if (-not (Test-Path -LiteralPath (Join-Path $Root 'src\01-Osnova.ps1')) -or -not (Test-Path -LiteralPath (Join-Path $Root '.gitignore'))) {
    Stop-Push "Skripta mora biti u folderu projekta CerIT (pored Build.bat i .gitignore). Sada je u: $Root"
}

# 1. repozitorij u ovom folderu (prvi put)
if (-not (Test-Path -LiteralPath (Join-Path $Root '.git'))) {
    Say 'Prvo pokretanje: pravim Git repozitorij u ovom folderu (fajlovi se ne mijenjaju).' 'Yellow'
    $o = @(Invoke-Git init -q -b $Branch)
    if ($script:GitRc -ne 0) { Stop-Push ("git init nije uspio:`n" + ($o -join "`n")) }
}
# folder na mreznom disku: Git trazi potvrdu da je folder pouzdan (safe.directory) - dodaje se samo ovaj folder
$o = @(Invoke-Git status --porcelain)
if ($script:GitRc -ne 0 -and ($o -join "`n") -match "safe\.directory '([^']+)'") {
    $sd = $Matches[1]
    [void](Invoke-Git config --global --add safe.directory $sd)
    Say "Folder je dodat u Git kao pouzdan: $sd" 'DarkGray'
    $o = @(Invoke-Git status --porcelain)
}
if ($script:GitRc -ne 0) { Stop-Push ("Git ne može da radi u ovom folderu:`n" + ($o -join "`n")) }

# 2. podesavanja samo za ovaj repozitorij (autor bez licne mejl adrese - GitHub noreply)
$u = (@(Invoke-Git remote get-url origin) -join '')
if ($script:GitRc -ne 0) { [void](Invoke-Git remote add origin $Repo) } elseif ($u -ne $Repo) { [void](Invoke-Git remote set-url origin $Repo) }
[void](Invoke-Git config core.autocrlf false)
[void](Invoke-Git config core.quotepath false)
[void](Invoke-Git config user.name 'sinisabecic')
[void](Invoke-Git config user.email 'sinisabecic@users.noreply.github.com')

# 3. stanje sa GitHub-a; GitHub = sadrzaj ovog foldera: zadnja verzija sa GitHub-a postaje osnova, fajlovi u folderu se NE diraju,
#    pa su razlika upravo izmjene u folderu (i one koje je Claude upisao, i tvoje)
Say 'Preuzimam stanje sa GitHub-a...'
$o = @(Invoke-Git fetch -q origin $Branch)
if ($script:GitRc -ne 0) { Stop-Push ("Ne mogu da preuzmem stanje sa GitHub-a (internet?):`n" + ($o -join "`n")) }
$o = @(Invoke-Git reset -q --mixed "origin/$Branch")
if ($script:GitRc -ne 0) { Stop-Push ("Ne mogu da postavim osnovu sa GitHub-a:`n" + ($o -join "`n")) }
[void](Invoke-Git add -A)
$ch = @(Invoke-Git diff --cached --name-status --no-renames)
if ($ch.Count -eq 0) { Say ''; Say 'Nema izmjena: GitHub je već isti kao ovaj folder.' 'Green'; exit 0 }

$names = @{ 'A' = 'novo'; 'M' = 'izmijenjeno'; 'D' = 'obrisano' }
Say ''
Say "Izmjene za slanje ($($ch.Count)):" 'Cyan'
foreach ($l in ($ch | Select-Object -First 60)) {
    $p = $l -split "`t"
    $k = $p[0].Substring(0, 1)
    Say ('  {0,-12} {1}' -f $(if ($names.ContainsKey($k)) { $names[$k] } else { $p[0] }), $p[-1])
}
if ($ch.Count -gt 60) { Say "  ... i još $($ch.Count - 60)" }

# 4. provjera povjerljivog: zabranjeni fajlovi i dodati redovi sa internom IP adresom, mejl adresom ili lozinkom
$bad = New-Object System.Collections.Generic.List[string]
foreach ($l in $ch) {
    $p = ($l -split "`t")[-1]
    if ($l -notmatch '^D' -and $p -match '(?i)(^|/)config\.ini$|\.lozinka$|(^|/)Posalji-Izvjestaje\.ini$|^dist/|^Skripte/') { $bad.Add("$p - ovaj fajl nikad ne ide na GitHub (provjeri .gitignore)") }
}
$file = ''
foreach ($l in @(Invoke-Git diff --cached -U0 --no-color --no-renames --diff-filter=AM)) {
    if ($l.StartsWith('+++ ')) { $file = $l.Substring(4) -replace '^b/', ''; continue }
    if (-not $l.StartsWith('+')) { continue }
    $x = $l.Substring(1)
    $why = ''
    if ($x -match '\b(192\.168|172\.(1[6-9]|2\d|3[01]))\.\d{1,3}\.\d{1,3}\b' -or ($x -match '\b10\.\d{1,3}\.\d{1,3}\.\d{1,3}\b' -and $x -notmatch '\b10\.0\.0\.5\b')) { $why = 'interna IP adresa' }
    elseif (($x -replace '[A-Za-z0-9._%+-]+@(firma\.com|example\.com|users\.noreply\.github\.com)\b', '') -match '[A-Za-z0-9._%+-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}\b') { $why = 'mejl adresa' }
    elseif ($x -match '(?i)\b(password|pwd)\s*=\s*[^\s;''"{}$<>]{3,}') { $why = 'lozinka' }
    if ($why) {
        $s = $x.Trim(); if ($s.Length -gt 110) { $s = $s.Substring(0, 110) + '...' }
        $bad.Add("$file - $($why): $s")
    }
}
if ($bad.Count -gt 0) {
    [void](Invoke-Git reset -q)
    Say ''
    Say 'Slanje je zaustavljeno - u izmjenama ima nečeg što ne smije na javni GitHub:' 'Red'
    foreach ($b in ($bad | Select-Object -First 25)) { Say "  $b" 'Yellow' }
    if ($bad.Count -gt 25) { Say "  ... i još $($bad.Count - 25)" 'Yellow' }
    Stop-Push 'Ukloni to (ili zamijeni primjerom, npr. ime@firma.com) i pokreni skriptu ponovo. Ništa nije poslato.'
}

# 5. opis, potvrda, commit i slanje
$ver = ''
try {
    $m0 = [regex]::Match([IO.File]::ReadAllText((Join-Path $Root 'src\01-Osnova.ps1')), '\$AppVersion\s*=\s*''([^'']+)''')
    if ($m0.Success) { $ver = ' ' + $m0.Groups[1].Value }
} catch { }
$def = 'Cer IT' + $ver + ' - izmjene ' + (Get-Date).ToString('dd.MM.yyyy HH:mm')
Say ''
$msg = Read-Host "Opis izmjena (Enter = '$def')"
if (-not $msg -or -not $msg.Trim()) { $msg = $def }
$ok = Read-Host 'Poslati na GitHub? (D/N)'
if ($ok -notmatch '^\s*[dDyY]') { [void](Invoke-Git reset -q); Say 'Ništa nije poslato.' 'Yellow'; exit 0 }
$tmp = [IO.Path]::GetTempFileName()
[IO.File]::WriteAllText($tmp, $msg.Trim() + "`n", (New-Object System.Text.UTF8Encoding($false)))
$o = @(Invoke-Git commit -q -F $tmp)
$rc = $script:GitRc
Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue
if ($rc -ne 0) { Stop-Push ("Commit nije uspio:`n" + ($o -join "`n")) }
Say 'Šaljem na GitHub (prvi put se otvara prijava na GitHub u browseru)...'
$o = @(Invoke-Git push origin "HEAD:$Branch")
if ($script:GitRc -ne 0) { Stop-Push ("Slanje nije uspjelo:`n" + ($o -join "`n") + "`n`nIzmjene ostaju u folderu - pokreni skriptu ponovo.") }
$h = (@(Invoke-Git rev-parse --short HEAD) -join '')
Say ''
Say "Poslato: $h - $($msg.Trim())" 'Green'
Say 'https://github.com/sinisabecic/cerit/commits/main' 'Green'
exit 0
