<#
    Cer IT - provjere izvornog koda prije izdanja (ne pokrece aplikaciju i ne dira bazu).
      0. imena fajlova: bez rezervisanih imena Windowsa (CON, PRN, AUX, NUL, COM1-9, LPT1-9 - i sa ekstenzijom)
      1. kodiranje: .ps1 fajlovi moraju biti UTF-8 sa BOM-om (inace Windows PowerShell 5.1 pogresno cita c, c, z, s, dj)
      2. sintaksa svakog modula; 2b. bez sintakse samo iz PowerShella 7 (?? ?. && || ?:) - 5.1 mora procitati fajl da pokaze poruku
      3. resursi: svaki Get-CerText / Get-CerBase64 fajl postoji; nema resursa koji se ne koristi
      4. XAML: ispravan XML, bez dvostrukih x:Name; StaticResource kljucevi postoje u stilovima
      4b. XAML se ucitava u WPF (svaki prozor sa stilovima, kao u aplikaciji) - samo na Windowsu
      5. DynamicResource cetke postoje u temi (04-Teme.ps1)
      6. FindName('...') -> element postoji u nekom prozoru
      7. pozvane funkcije (Glagol-Imenica) su definisane ili su ugradjene komande
      7e. DataTable se ne vraca kroz $( ) (razmota se u niz redova)
      8. sastavljanje u jedan fajl (u privremeni folder) i provjera sintakse
    Pokretanje (PowerShell 7.6, od 4.0.0):  pwsh.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\alati\Test-CerIT.ps1
#>
[CmdletBinding()]
param()
$root = Split-Path -Parent $PSScriptRoot
$script:errors = 0; $script:warnings = 0
function Write-Ok([string]$m) { Write-Host "  OK    $m" -ForegroundColor Green }
function Write-Err([string]$m) { Write-Host "  GRESKA  $m" -ForegroundColor Red; $script:errors++ }
function Write-Warn([string]$m) { Write-Host "  PAZNJA  $m" -ForegroundColor Yellow; $script:warnings++ }
function Read-Utf8([string]$p) { return [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8) }

$mods = @(Get-ChildItem -LiteralPath (Join-Path $root 'src') -Filter '*.ps1' | Sort-Object @{ Expression = { [int]($_.Name -replace '^(\d+).*$', '$1') } }, @{ Expression = { $_.Name } })
$ps1 = @($mods) + @(Get-ChildItem -LiteralPath (Join-Path $root 'alati') -Filter '*.ps1') + @(Get-Item -LiteralPath (Join-Path $root 'CerIT.ps1'))
$code = ($mods | ForEach-Object { Read-Utf8 $_.FullName }) -join "`r`n"

Write-Host '0. Imena fajlova'
$reserved = @('CON', 'PRN', 'AUX', 'NUL', 'CONIN$', 'CONOUT$') + @(0..9 | ForEach-Object { "COM$_"; "LPT$_" })
$badNames = @(Get-ChildItem -LiteralPath $root -Recurse -Force | Where-Object {
    $reserved -contains ($_.Name.Split('.')[0].ToUpperInvariant()) -or $_.Name -match '[<>:"|?*]' -or $_.Name -match '[. ]$' })
$badNames | ForEach-Object { Write-Err "nedozvoljeno ime u Windowsu: $($_.FullName.Substring($root.Length + 1))" }
# i imena resursa na koja upucuje kod (fajl mozda ne postoji, npr. preimenovan pri raspakivanju)
foreach ($r in @([regex]::Matches((@(Get-ChildItem -LiteralPath (Join-Path $root 'src') -Filter '*.ps1') | ForEach-Object { Read-Utf8 $_.FullName }) -join "`n", "Get-Cer(?:Text|Base64) '([^']+)'") | ForEach-Object { $_.Groups[1].Value })) {
    $leaf = Split-Path -Leaf $r
    if ($reserved -contains ($leaf.Split('.')[0].ToUpperInvariant())) { Write-Err "resurs '$r' ima rezervisano ime u Windowsu (npr. prn) - preimenuj ga"; $badNames += $r }
}
if (-not $badNames.Count) { Write-Ok 'bez rezervisanih imena i nedozvoljenih znakova' }

$numBad = @($mods | Where-Object { $_.Name -notmatch '^\d{2}-[\w-]+\.ps1$' })
$numBad | ForEach-Object { Write-Err "naziv modula mora biti NN-Naziv.ps1: $($_.Name)" }
# dva modula sa istim brojem su obicno ostatak preimenovanja; 36 je namjerno tri (4.18.0: svi brojevi 00-43 su zauzeti, redoslijed je po nazivu)
$numDup = @($mods | Group-Object { $_.Name.Substring(0, 2) } | Where-Object { $_.Count -gt 1 -and ((@($_.Group | ForEach-Object { $_.Name } | Sort-Object)) -join '|') -ne '36-Kontakti.ps1|36-Mreza.ps1|36-Racunari-radnje.ps1' })
$numDup | ForEach-Object { Write-Err "isti broj modula: $(($_.Group | ForEach-Object { $_.Name }) -join ', ')" }
if ($mods.Count -and $mods[-1].Name -notmatch '-Start\.ps1$') { Write-Err "posljednji modul mora biti ...-Start.ps1 (on pokrece aplikaciju; moduli poslije njega se ne bi ucitali): $($mods[-1].Name)" }

Write-Host '1. Kodiranje (UTF-8 sa BOM-om)'
$bad = @($ps1 | Where-Object { $b = [IO.File]::ReadAllBytes($_.FullName); -not ($b.Length -ge 3 -and $b[0] -eq 0xEF -and $b[1] -eq 0xBB -and $b[2] -eq 0xBF) })
if ($bad.Count) { $bad | ForEach-Object { Write-Err "bez BOM-a: $($_.Name)" } } else { Write-Ok "$($ps1.Count) fajlova" }

Write-Host '2. Sintaksa modula'
$nErr = 0
foreach ($m in $mods) {
    $e = $null; $tk = $null; [void][System.Management.Automation.Language.Parser]::ParseInput((Read-Utf8 $m.FullName), [ref]$tk, [ref]$e)
    foreach ($x in @($e)) { if ($x) { Write-Err "$($m.Name) red $($x.Extent.StartLineNumber): $($x.Message)"; $nErr++ } }
    # PowerShell tipografske navodnike (U+201C/D/E, U+2018/9) cita kao obicne: dvostruki string sa njima se raspadne na vise argumenata (3.40.2)
    foreach ($t in @($tk)) {
        if ($t -isnot [System.Management.Automation.Language.StringToken]) { continue }
        $tx = $t.Extent.Text
        if ($tx.Length -gt 0 -and (([string]$tx[0]) -match '[\u201C\u201D\u201E\u2018\u2019\u201A\u201B]' -or ([string]$tx[$tx.Length - 1]) -match '[\u201C\u201D\u201E\u2018\u2019\u201A\u201B]')) {
            Write-Err "$($m.Name) red $($t.Extent.StartLineNumber): tipografski navodnik zatvara string (sastavi tekst od stringova u jednostrukim navodnicima): $($tx.Substring(0, [Math]::Min(60, $tx.Length)))"; $nErr++
        }
    }
}
if (-not $nErr) { Write-Ok "$($mods.Count) modula (i bez tipografskih navodnika kao granica stringa)" }

Write-Host '2b. Sintaksa citljiva i u Windows PowerShellu 5.1 (4.0.0)'
# Cer IT radi na PowerShellu 7.6, ali pokrenut u 5.1 mora procitati cijeli fajl da bi se sam prebacio u pwsh.exe ili pokazao
# poruku. Zato bez operatora koji postoje samo u PowerShellu 7: ?? ??= ?. ?[ && || i ternarnog ? :
$ps7Kinds = @('QuestionQuestion', 'QuestionQuestionEquals', 'QuestionDot', 'QuestionLBracket', 'AndAnd', 'OrOr', 'QuestionMark')
$n7 = 0
foreach ($m in @($mods) + @(Get-Item -LiteralPath (Join-Path $root 'CerIT.ps1'))) {
    $tk = $null; $e = $null; [void][System.Management.Automation.Language.Parser]::ParseInput((Read-Utf8 $m.FullName), [ref]$tk, [ref]$e)
    foreach ($t in @($tk)) { if ($t -and $ps7Kinds -contains [string]$t.Kind) { Write-Err "$($m.Name) red $($t.Extent.StartLineNumber): '$($t.Text)' postoji samo u PowerShellu 7 (Windows PowerShell 5.1 ne bi procitao fajl)"; $n7++ } }
}
if (-not $n7) { Write-Ok 'bez sintakse samo iz PowerShella 7' }

Write-Host '3. Resursi'
$refs = @([regex]::Matches($code, "Get-Cer(?:Text|Base64) '([^']+)'") | ForEach-Object { $_.Groups[1].Value })
$missing = @($refs | Where-Object { -not (Test-Path -LiteralPath (Join-Path $root $_)) })
$missing | ForEach-Object { Write-Err "nedostaje: $_" }
$all = @(foreach ($d in 'xaml', 'sql', 'resursi') { Get-ChildItem -LiteralPath (Join-Path $root $d) -File -ErrorAction SilentlyContinue | ForEach-Object { "$d\$($_.Name)" } })
$unused = @($all | Where-Object { $refs -notcontains $_ })
$unused = @($unused | Where-Object { $_ -ne 'resursi\CerIT.ico' })          # ikonicu .exe-a koristi Build-CerIT.ps1, ne aplikacija
$unused | ForEach-Object { Write-Warn "ne koristi se: $_" }
if (-not $missing.Count) { Write-Ok "$($refs.Count) resursa (xaml: $(@($refs -like 'xaml\*').Count), sql: $(@($refs -like 'sql\*').Count))" }

Write-Host '4. XAML'
$styles = Read-Utf8 (Join-Path $root 'xaml\styles.xaml')
$keys = @{}
foreach ($k in [regex]::Matches($styles, 'x:Key="([^"]+)"')) { $keys[$k.Groups[1].Value] = $true }
$names = @{}; $xamlErr = 0
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $root 'xaml') -Filter '*.xaml')) {
    $x = Read-Utf8 $f.FullName
    if ($f.Name -eq 'styles.xaml') { $doc = '<ResourceDictionary xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml">' + $x + '</ResourceDictionary>' }
    else { $doc = $x.Replace('__RES__', '') }
    try { [void]([xml]$doc) } catch { Write-Err "$($f.Name): neispravan XML - $($_.Exception.Message)"; $xamlErr++; continue }
    # imena unutar sablona (ControlTemplate / DataTemplate) su u posebnom opsegu imena - ne broje se
    $xn = [regex]::Replace($x, '(?s)<(ControlTemplate|DataTemplate)\b.*?</\1>', '')
    if ($f.Name -eq 'styles.xaml') { $xn = '' }
    $local = @{}
    foreach ($n in [regex]::Matches($xn, 'x:Name="([^"]+)"')) {
        $v = $n.Groups[1].Value
        if ($local.ContainsKey($v)) { Write-Err "$($f.Name): x:Name '$v' dva puta"; $xamlErr++ }
        $local[$v] = $true; $names[$v] = $true
    }
    foreach ($s in [regex]::Matches($x, '\{StaticResource ([^}\s]+)\}')) {
        if (-not $keys.ContainsKey($s.Groups[1].Value) -and -not [regex]::IsMatch($x, 'x:Key="' + [regex]::Escape($s.Groups[1].Value) + '"')) { Write-Err "$($f.Name): StaticResource '$($s.Groups[1].Value)' ne postoji"; $xamlErr++ }
    }
}
if (-not $xamlErr) { Write-Ok "$(@(Get-ChildItem -LiteralPath (Join-Path $root 'xaml') -Filter '*.xaml').Count) prozora / stilova" }

Write-Host '4b. XAML u WPF-u (ucitavanje prozora, bez prikaza)'
# Pravi WPF parser: hvata pogresna svojstva, tipove i vrijednosti koje XML provjera ne vidi. Treba Windows i STA nit.
if ($env:OS -ne 'Windows_NT') { Write-Host '  -     preskoceno (nije Windows)' -ForegroundColor DarkGray }
elseif ([Threading.Thread]::CurrentThread.ApartmentState -ne 'STA') { Write-Warn 'preskoceno: PowerShell nije pokrenut u STA rezimu (pwsh.exe -STA)' }
else {
    try {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml
        $wpfErr = 0; $wpfN = 0
        foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $root 'xaml') -Filter '*.xaml')) {
            $x = Read-Utf8 $f.FullName
            if ($f.Name -eq 'styles.xaml') { $x = '<ResourceDictionary xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml">' + $x + '</ResourceDictionary>' }
            else { $x = $x.Replace('__RES__', $styles) }
            try { [void][System.Windows.Markup.XamlReader]::Parse($x); $wpfN++ }
            catch {
                $m = $_.Exception; while ($m.InnerException) { $m = $m.InnerException }
                Write-Err "$($f.Name): $($m.Message)"; $wpfErr++
            }
        }
        if (-not $wpfErr) { Write-Ok "$wpfN XAML fajlova se ucitava bez greske" }
    } catch { Write-Warn "WPF provjera nije pokrenuta: $($_.Exception.Message)" }
}

Write-Host '5. Boje teme (DynamicResource)'
$theme = Read-Utf8 (Join-Path $root 'src\04-Teme.ps1')
$pal = @{}
$tamna = [regex]::Match($theme, "Tamna = @\{[^\n]*P = \[ordered\]@\{(?s)(.*?)\} \}")
foreach ($k in [regex]::Matches($tamna.Groups[1].Value, '(\w+Brush) =')) { $pal[$k.Groups[1].Value] = $true }
foreach ($k in [regex]::Matches($theme, "\`$p\['(\w+Brush)'\]")) { $pal[$k.Groups[1].Value] = $true }
foreach ($k in [regex]::Matches($theme, "Resources\['(\w+Brush)'\]")) { $pal[$k.Groups[1].Value] = $true }
$dyn = @{}
foreach ($f in @(Get-ChildItem -LiteralPath (Join-Path $root 'xaml') -Filter '*.xaml')) { foreach ($d in [regex]::Matches((Read-Utf8 $f.FullName), '\{DynamicResource (\w+Brush)\}')) { $dyn[$d.Groups[1].Value] = $true } }
foreach ($d in [regex]::Matches($code, "SetResourceReference\([^,]+,\s*'(\w+Brush)'\)")) { $dyn[$d.Groups[1].Value] = $true }
$noPal = @($dyn.Keys | Where-Object { -not $pal.ContainsKey($_) } | Sort-Object)
$noPal | ForEach-Object { Write-Err "cetka '$_' se koristi, a nema je u temi" }
if (-not $noPal.Count) { Write-Ok "$($dyn.Count) cetki, sve postoje u temi ($($pal.Count))" }

Write-Host '6. Elementi prozora (FindName)'
$fn = @([regex]::Matches($code, "FindName\('(\w+)'\)") | ForEach-Object { $_.Groups[1].Value } | Sort-Object -Unique)
$noEl = @($fn | Where-Object { -not $names.ContainsKey($_) })
$noEl | ForEach-Object { Write-Err "FindName('$_'): element ne postoji ni u jednom prozoru" }
if (-not $noEl.Count) { Write-Ok "$($fn.Count) imena" }

Write-Host '6b. Elementi po prozoru (FindName u prozoru napravljenom iz tog XAML-a)'
# $w = New-WpfWindow $nekiXaml  ->  $w.FindName('X') i foreach ($n in @('A','B')) { ... $w.FindName($n) } moraju postojati u tom XAML-u
$resFile = @{}
foreach ($m in [regex]::Matches($code, "(?m)^\s*\`$(\w+)\s*=\s*Get-CerText\s+'(xaml\\[^']+)'")) { $resFile[$m.Groups[1].Value] = $m.Groups[2].Value }
$xamlNames = @{}
foreach ($k in $resFile.Keys) {
    $p = Join-Path $root $resFile[$k]
    if (Test-Path -LiteralPath $p) { $xamlNames[$k] = @([regex]::Matches((Read-Utf8 $p), 'x:Name="([^"]+)"') | ForEach-Object { $_.Groups[1].Value }) }
}
$winBad = 0; $winChecked = 0
$astW = [System.Management.Automation.Language.Parser]::ParseInput($code, [ref]$null, [ref]$null)
$scopes = @($astW.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) | ForEach-Object { $_.Body }) + @($astW)
foreach ($sc in $scopes) {
    $nested = { param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }
    $asg = @($sc.FindAll({ param($n) $n -is [System.Management.Automation.Language.AssignmentStatementAst] -and $n.Right.Extent.Text -match '^New-WpfWindow\s+\$(\w+)' }, $false))
    foreach ($a in $asg) {
        if ($a.Right.Extent.Text -notmatch '^New-WpfWindow\s+\$(\w+)') { continue }
        $res = $Matches[1]; $var = $a.Left.Extent.Text.TrimStart('$')
        if (-not $xamlNames.ContainsKey($res)) { continue }
        $names = $xamlNames[$res]
        $body = $sc.Extent.Text
        foreach ($m in [regex]::Matches($body, '\$' + $var + "\.FindName\('([^']+)'\)")) {
            $winChecked++
            if ($names -notcontains $m.Groups[1].Value) { $winBad++; Write-Err "$($resFile[$res]): nema elementa '$($m.Groups[1].Value)' (kod: `$$var.FindName)" }
        }
        foreach ($m in [regex]::Matches($body, "foreach\s*\(\s*\`$(\w+)\s+in\s+@\(([^)]*)\)\s*\)\s*\{[^}]*\`$" + $var + "\.FindName\(\`$(\w+)\)")) {
            if ($m.Groups[1].Value -ne $m.Groups[3].Value) { continue }
            foreach ($q in [regex]::Matches($m.Groups[2].Value, "'([^']+)'")) {
                $winChecked++
                if ($names -notcontains $q.Groups[1].Value) { $winBad++; Write-Err "$($resFile[$res]): nema elementa '$($q.Groups[1].Value)' (spisak u foreach)" }
            }
        }
    }
}
# indikator ucitavanja: ako prozor ima LoaderPanel, mora imati i LoaderArc, LoaderText i LoaderCancel
foreach ($k in $xamlNames.Keys) {
    $n = $xamlNames[$k]
    if ($n -contains 'LoaderPanel') { foreach ($need in 'LoaderArc', 'LoaderText', 'LoaderCancel') { if ($n -notcontains $need) { $winBad++; Write-Err "$($resFile[$k]): indikator ucitavanja nema '$need'" } } }
}
if ($winChecked -eq 0) { Write-Err 'provjera po prozoru nije nasla nijedan FindName - provjera ne radi' }
elseif (-not $winBad) { Write-Ok "$winChecked imena provjereno u svom prozoru; indikatori ucitavanja potpuni" }

Write-Host '7. Funkcije'

# pozivi i definicije iz parsera (komentari i tekst se ne broje); Get-CerText je u CerIT.ps1 (u izdanju ga zamijeni build)
$ast = [System.Management.Automation.Language.Parser]::ParseInput($code, [ref]$null, [ref]$null)
$defList = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true) | ForEach-Object { $_.Name })
$defs = @{}; foreach ($d in $defList) { $defs[$d] = $true }
$calls = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true) | ForEach-Object { $_.GetCommandName() } |
           Where-Object { $_ -and $_ -match '^[A-Za-z]+-[A-Za-z]\w*$' } | Sort-Object -Unique)
$undef = @($calls | Where-Object { -not $defs.ContainsKey($_) -and $_ -ne 'Get-CerText' -and $_ -ne 'Get-CerBase64' -and -not (Get-Command $_ -ErrorAction SilentlyContinue) -and -not ($env:OS -ne 'Windows_NT' -and $_ -match '-Cim[A-Z]') })      # Cim komande postoje samo na Windowsu
$undef | ForEach-Object { Write-Err "poziv funkcije koja nije definisana: $_" }
if (-not $undef.Count) { Write-Ok "$($defs.Count) funkcija, $($calls.Count) razlicitih poziva - svi pokriveni" }
$dup = @($defList | Group-Object | Where-Object { $_.Count -gt 1 })
$dup | ForEach-Object { Write-Warn "funkcija definisana vise puta (vazi zadnja): $($_.Name)" }

Write-Host '7b. Slike (byte[]) kroz $( )'
# $( if ... ) "razmota" byte[] u object[] - slika se vise ne prepoznaje. Koristiti Get-ByteArray / return , $niz.
$trap = @([regex]::Matches($code, '(?m)^.*=\s*\$\(\s*if\s*\([^)]*-is\s*\[byte\[\]\][^\n]*$') | ForEach-Object { $_.Value.Trim() })
$trap += @([regex]::Matches($code, '(?im)^.*\breturn\s+\(?\s*Get-ByteArray\b.*$') | ForEach-Object { $_.Value.Trim() })
$trap | ForEach-Object { Write-Warn "moguce razmotavanje slike: $_" }
if (-not $trap.Count) { Write-Ok 'nema' }

Write-Host '7c. Liste vracene kao jedan objekat (return , $lista)'
# @(Funkcija) oko takve funkcije daje niz sa JEDNIM elementom - samom listom (npr. kljuc oblika postane prazan)
$commaFns = @{}
foreach ($fd in $ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
    $rets = $fd.Body.FindAll({ param($n) $n -is [System.Management.Automation.Language.ReturnStatementAst] -and $n.Pipeline -is [System.Management.Automation.Language.PipelineAst] }, $true)
    foreach ($r in $rets) {
        $el = $r.Pipeline.PipelineElements
        if ($el.Count -eq 1 -and $el[0] -is [System.Management.Automation.Language.CommandExpressionAst] -and
            $el[0].Expression -is [System.Management.Automation.Language.ArrayLiteralAst] -and $el[0].Expression.Elements.Count -eq 1) { $commaFns[$fd.Name] = $true }
    }
}
$wrapped = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.ArrayExpressionAst] }, $true) | Where-Object {
    $st = $_.SubExpression.Statements
    $st.Count -eq 1 -and $st[0] -is [System.Management.Automation.Language.PipelineAst] -and $st[0].PipelineElements.Count -eq 1 -and
    $st[0].PipelineElements[0] -is [System.Management.Automation.Language.CommandAst] -and $commaFns.ContainsKey([string]$st[0].PipelineElements[0].GetCommandName()) })
$wrapped | ForEach-Object { Write-Err "@($($_.SubExpression.Statements[0].PipelineElements[0].GetCommandName()) ...) daje niz sa listom kao jednim elementom: $($_.Extent.Text)" }
# Funkcija | ForEach-Object / Where-Object ...: pipeline dobija CIJELU listu kao jedan element ($_ je lista, ne red).
# Ispravno: $x = Funkcija; $x | ... ili (Funkcija) | ...
$piped = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.PipelineAst] -and $n.PipelineElements.Count -gt 1 -and
                                    $n.PipelineElements[0] -is [System.Management.Automation.Language.CommandAst] }, $true) | Where-Object {
    $commaFns.ContainsKey([string]$_.PipelineElements[0].GetCommandName()) })
$piped | ForEach-Object { Write-Err "$($_.PipelineElements[0].GetCommandName()) | ... salje listu kao JEDAN element pipeline-u: $($_.Extent.Text.Substring(0, [Math]::Min(110, $_.Extent.Text.Length)))" }
if (-not $wrapped.Count -and -not $piped.Count) { Write-Ok "$($commaFns.Count) funkcija vraca listu kao jedan objekat - nijedna nije omotana u @( ) niti poslata direktno u pipeline" }

Write-Host '7d. Redoslijed ucitavanja (funkcija pozvana pri ucitavanju mora vec biti definisana)'
# Moduli se ucitavaju redom; kod na najvisem nivou modula (i funkcije koje on poziva) izvrsava se odmah.
# Blokovi { } koji se izvrsavaju kasnije (Add_Click, Add_Tick, Invoke-Later, dodjela u promjenljivu) se ne racunaju.
$runNow = @('ForEach-Object', 'Where-Object', 'Sort-Object', 'Select-Object', 'Group-Object', 'Measure-Object', '%', '?')
$modAst = @{}; $defMod = @{}; $defAst = @{}
for ($mi = 0; $mi -lt $mods.Count; $mi++) {
    $a = [System.Management.Automation.Language.Parser]::ParseInput((Read-Utf8 $mods[$mi].FullName), [ref]$null, [ref]$null)
    $modAst[$mi] = $a
    foreach ($fd in $a.FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) {
        if (-not $defMod.ContainsKey($fd.Name)) { $defMod[$fd.Name] = $mi; $defAst[$fd.Name] = $fd }
    }
}
# Pozivi koji se izvrsavaju odmah u datom bloku (bez ugnijezdjenih funkcija i odlozenih { } blokova)
function Get-NowCalls($root) {
    $res = New-Object System.Collections.ArrayList
    foreach ($c in $root.FindAll({ param($n) $n -is [System.Management.Automation.Language.CommandAst] }, $true)) {
        $p = $c.Parent; $deferred = $false
        while ($null -ne $p -and -not [object]::ReferenceEquals($p, $root)) {
            if ($p -is [System.Management.Automation.Language.FunctionDefinitionAst]) { $deferred = $true; break }
            if ($p -is [System.Management.Automation.Language.ScriptBlockExpressionAst]) {
                $pp = $p.Parent
                $isRun = ($pp -is [System.Management.Automation.Language.CommandAst] -and $runNow -contains [string]$pp.GetCommandName()) -or
                         ($pp -is [System.Management.Automation.Language.CommandAst] -and ($pp.InvocationOperator -eq 'Ampersand' -or $pp.InvocationOperator -eq 'Dot'))
                if (-not $isRun) { $deferred = $true; break }
            }
            $p = $p.Parent
        }
        if (-not $deferred) { $n = $c.GetCommandName(); if ($n) { [void]$res.Add(@{ Name = $n; Offset = $c.Extent.StartOffset }) } }
    }
    return , $res
}
$memo = @{}
function Get-Reach([string]$fn) {      # funkcije koje $fn (posredno) poziva odmah
    if ($memo.ContainsKey($fn)) { return $memo[$fn] }
    $memo[$fn] = @()
    $set = New-Object System.Collections.Generic.HashSet[string]
    foreach ($c in (Get-NowCalls $defAst[$fn].Body)) {
        if (-not $defMod.ContainsKey($c.Name)) { continue }
        if ($set.Add($c.Name)) { foreach ($x in (Get-Reach $c.Name)) { [void]$set.Add($x) } }
    }
    $memo[$fn] = @($set)
    return $memo[$fn]
}
$ordBad = 0; $ordChecked = 0
for ($mi = 0; $mi -lt $mods.Count; $mi++) {
    if ($mods[$mi].Name -match '-Start\.ps1$') { continue }      # Start pokrece aplikaciju - tada su svi moduli ucitani
    $defsHere = @{}
    foreach ($fd in $modAst[$mi].FindAll({ param($n) $n -is [System.Management.Automation.Language.FunctionDefinitionAst] }, $true)) { $defsHere[$fd.Name] = $fd.Extent.StartOffset }
    foreach ($c in (Get-NowCalls $modAst[$mi])) {
        if (-not $defMod.ContainsKey($c.Name)) { continue }
        $ordChecked++
        $late = @()
        if ($defMod[$c.Name] -gt $mi -or ($defMod[$c.Name] -eq $mi -and $defsHere.ContainsKey($c.Name) -and $defsHere[$c.Name] -gt $c.Offset)) { $late += , @($c.Name, '') }
        foreach ($g in (Get-Reach $c.Name)) { if ($defMod[$g] -gt $mi) { $late += , @($g, " (preko $($c.Name))") } }
        foreach ($l in $late) { $ordBad++; Write-Err "$($mods[$mi].Name) pri ucitavanju poziva $($l[0])$($l[1]), a ona je definisana kasnije ($($mods[$defMod[$l[0]]].Name))" }
    }
}
if ($ordChecked -eq 0) { Write-Err 'provjera redoslijeda nije nasla nijedan poziv - provjera ne radi' }
elseif (-not $ordBad) { Write-Ok "$ordChecked poziva pri ucitavanju - sve funkcije su vec definisane" }

Write-Host '7e. DataTable kroz $( ) (3.70.1)'
# $( if ... { $ds.Tables[n] } ) "razmota" DataTable u niz redova: .Rows postane niz $null, a $red['Kolona'] baca
# "Cannot index into a null array" (Izvjestaji / sektori, 3.68.0 - 3.70.0). Prvo u promjenljivu ($t = $null; if (...) { $t = ... }).
$dtTrap = @($ast.FindAll({ param($n) $n -is [System.Management.Automation.Language.SubExpressionAst] }, $true) | Where-Object {
    @($_.FindAll({ param($x) $x -is [System.Management.Automation.Language.IndexExpressionAst] -and $x.Target -is [System.Management.Automation.Language.MemberExpressionAst] -and
                             [string]$x.Target.Member -eq 'Tables' -and $x.Parent -is [System.Management.Automation.Language.CommandExpressionAst] -and
                             $x.Parent.Parent -is [System.Management.Automation.Language.PipelineAst] -and $x.Parent.Parent.PipelineElements.Count -eq 1 }, $true)).Count -gt 0 })
$dtTrap | ForEach-Object { Write-Err "DataTable iz `$( ) se razmota u redove: $($_.Extent.Text.Substring(0, [Math]::Min(110, $_.Extent.Text.Length)))" }
if (-not $dtTrap.Count) { Write-Ok 'nema' }

Write-Host '8. Sastavljanje u jedan fajl'
$tmp = Join-Path ([IO.Path]::GetTempPath()) ("CerIT_test_{0}.ps1" -f [Guid]::NewGuid().ToString('N').Substring(0, 8))
try {
    & (Join-Path $PSScriptRoot 'Build-CerIT.ps1') -Izlaz $tmp 6>$null | Out-Null
    Write-Ok "sastavljeno i provjereno ($([Math]::Round(([IO.FileInfo]$tmp).Length / 1KB)) KB)"
} catch { Write-Err "sastavljanje: $($_.Exception.Message)" }
finally { Remove-Item -LiteralPath $tmp -ErrorAction SilentlyContinue }

Write-Host ''
if ($script:errors) { Write-Host "Gresaka: $script:errors, upozorenja: $script:warnings" -ForegroundColor Red; exit 1 }
Write-Host "Sve provjere su prosle (upozorenja: $script:warnings)." -ForegroundColor Green
exit 0
