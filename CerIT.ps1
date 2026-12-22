<#
    Cer IT - pokretanje iz IZVORNOG KODA (razvoj i testiranje izmjena).

    Moduli iz src\ se ucitavaju redom (po broju na pocetku naziva) u isti opseg, kao da su jedan fajl.
    Prozori (xaml\), SQL upiti (sql\) i sablon config.ini (resursi\) se citaju iz zasebnih fajlova.
    config.ini se koristi iz ovog foldera (pored CerIT.ps1).

    Od 4.0.0 Cer IT radi na PowerShellu 7.6+ (pwsh.exe, .NET 10). Pokrenut u Windows PowerShellu 5.1 sam se prebaci u pwsh.exe.

    Za korisnike se pravi JEDAN fajl, kao i do sada:
        pwsh.exe -NoProfile -ExecutionPolicy Bypass -File .\alati\Build-CerIT.ps1     ->  dist\CerIT.ps1 (Build.bat: i CerIT.exe)
    Provjere prije izdanja:
        pwsh.exe -STA -NoProfile -ExecutionPolicy Bypass -File .\alati\Test-CerIT.ps1

    Pokretanje iz izvornog koda:
        pwsh.exe -STA -NoProfile -ExecutionPolicy Bypass -File .\CerIT.ps1
#>
$CerRoot   = $PSScriptRoot
$CerAppDir = $PSScriptRoot

# Tekst resursa (xaml\..., sql\..., resursi\...). Jedan zavrsni prelom reda se uklanja, kao u sastavljenom fajlu.
function Get-CerText([string]$rel) {
    $p = Join-Path $CerRoot $rel
    if (-not (Test-Path -LiteralPath $p)) { throw "Cer IT: nedostaje resurs '$rel' ($p)." }
    $t = [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
    if ($t.EndsWith("`r`n")) { $t = $t.Substring(0, $t.Length - 2) } elseif ($t.EndsWith("`n")) { $t = $t.Substring(0, $t.Length - 1) }
    return ($t -replace "`r?`n", "`r`n")
}
# Binarni resurs (npr. zip editora) kao base64 tekst; u izdanju ga build zamijeni samim tekstom
function Get-CerBase64([string]$rel) {
    $p = Join-Path $CerRoot $rel
    if (-not (Test-Path -LiteralPath $p)) { throw "Cer IT: nedostaje resurs '$rel' ($p)." }
    return [Convert]::ToBase64String([IO.File]::ReadAllBytes($p))
}

# redoslijed po broju na pocetku naziva (00, 01, ... 33) - isto kao Build-CerIT.ps1
foreach ($CerModule in @(Get-ChildItem -LiteralPath (Join-Path $CerRoot 'src') -Filter '*.ps1' | Sort-Object @{ Expression = { [int]($_.Name -replace '^(\d+).*$', '$1') } }, @{ Expression = { $_.Name } })) {
    . $CerModule.FullName
}
