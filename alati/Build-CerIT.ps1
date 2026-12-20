<#
    Cer IT - sastavljanje izdanja: svi moduli iz src\ (redom) i resursi (xaml\, sql\, resursi\) u JEDAN fajl
    dist\CerIT.ps1 (i dist\CerIT.exe sa -Exe). Verzija nije u nazivu fajla: u aplikaciji je ($AppVersion), a .exe je ima i u
    svojstvima fajla (Detalji - Verzija fajla). Objava za ostale korisnike: Cer IT - Podesavanja - Verzija i azuriranje.

    Pokretanje (Windows PowerShell 5.1 ili PowerShell 7), najlakse preko Build.bat:
        powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\alati\Build-CerIT.ps1
        powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\alati\Build-CerIT.ps1 -Exe
        powershell.exe -NoProfile -ExecutionPolicy Bypass -File .\alati\Build-CerIT.ps1 -Izlaz C:\CerIT\CerIT.ps1
    -Exe: poslije .ps1 pravi i .exe pored njega (modul ps2exe: Install-Module ps2exe -Scope CurrentUser).
          Ikonica: %APPDATA%\CerIT\ikona.ico (Podesavanja - Izgled), inace resursi\CerIT.ico. config.ini se koristi iz foldera u kome je .exe.
#>
[CmdletBinding()]
param([string]$Izlaz, [switch]$Exe)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent $PSScriptRoot
$utf8Bom = New-Object System.Text.UTF8Encoding($true)

function Read-CerResource([string]$rel) {
    $p = Join-Path $root $rel
    if (-not (Test-Path -LiteralPath $p)) { throw "Nedostaje resurs '$rel'." }
    $c = [IO.File]::ReadAllText($p, [Text.Encoding]::UTF8)
    if ($c.EndsWith("`r`n")) { $c = $c.Substring(0, $c.Length - 2) } elseif ($c.EndsWith("`n")) { $c = $c.Substring(0, $c.Length - 1) }
    $c = ($c -replace "`r?`n", "`r`n")
    if ($c -match "(?m)^'@") { throw "Resurs '$rel' ima red koji pocinje sa '@ - ne moze se ugraditi kao here-string." }
    return $c
}

$mods = @(Get-ChildItem -LiteralPath (Join-Path $root 'src') -Filter '*.ps1' | Sort-Object @{ Expression = { [int]($_.Name -replace '^(\d+).*$', '$1') } }, @{ Expression = { $_.Name } })
if ($mods.Count -eq 0) { throw 'U src\ nema modula.' }
$sb = New-Object System.Text.StringBuilder
$nRes = 0
$rx = [regex]"Get-Cer(Text|Base64) '([^']+)'"
foreach ($m in $mods) {
    $t = [IO.File]::ReadAllText($m.FullName, [Text.Encoding]::UTF8)
    $t = ($t -replace "`r?`n", "`r`n")
    $pos = 0
    foreach ($mm in $rx.Matches($t)) {
        [void]$sb.Append($t, $pos, $mm.Index - $pos)
        if ($mm.Groups[1].Value -eq 'Base64') {
            $p = Join-Path $root $mm.Groups[2].Value
            if (-not (Test-Path -LiteralPath $p)) { throw "Nedostaje resurs '$($mm.Groups[2].Value)'." }
            $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($p))
            $lines = for ($i = 0; $i -lt $b64.Length; $i += 120) { $b64.Substring($i, [Math]::Min(120, $b64.Length - $i)) }
            [void]$sb.Append("@'`r`n").Append(($lines -join "`r`n")).Append("`r`n'@")
        } else {
            [void]$sb.Append("@'`r`n").Append((Read-CerResource $mm.Groups[2].Value)).Append("`r`n'@")
        }
        $pos = $mm.Index + $mm.Length
        $nRes++
    }
    [void]$sb.Append($t, $pos, $t.Length - $pos)
}
$full = $sb.ToString()
$ver = $(if ($full -match "\`$AppVersion\s*=\s*'([^']+)'") { $Matches[1] } else { 'dev' })

# provjera sintakse sastavljenog fajla
$errs = $null
[void][System.Management.Automation.Language.Parser]::ParseInput($full, [ref]$null, [ref]$errs)
if ($errs -and $errs.Count -gt 0) {
    $errs | Select-Object -First 10 | ForEach-Object { Write-Host "  red $($_.Extent.StartLineNumber): $($_.Message)" -ForegroundColor Red }
    throw "Sastavljeni fajl ima sintaksnih gresaka: $($errs.Count)."
}
if (-not $Izlaz) {
    $dist = Join-Path $root 'dist'
    if (-not (Test-Path -LiteralPath $dist)) { [void](New-Item -ItemType Directory -Path $dist) }
    $Izlaz = Join-Path $dist 'CerIT.ps1'
}
[IO.File]::WriteAllText($Izlaz, $full, $utf8Bom)
$hash = (Get-FileHash -LiteralPath $Izlaz -Algorithm SHA256).Hash.Substring(0, 16)
$verExe = $(if ($ver -match '^\d+\.\d+\.\d+$') { "$ver.0" } elseif ($ver -match '^\d+(\.\d+){3}$') { $ver } else { '0.0.0.0' })
Write-Host ("Cer IT {0}: {1} modula, {2} resursa, {3:N0} redova, {4:N0} KB  ->  {5}  (SHA256 {6}...)" -f $ver, $mods.Count, $nRes, ($full.Split("`n").Count), (([IO.FileInfo]$Izlaz).Length / 1KB), $Izlaz, $hash) -ForegroundColor Green

# -Exe: isti fajl kompajliran u .exe (ps2exe), bez konzole, STA (potrebno za WPF)
if ($Exe) {
    if (-not (Get-Command Invoke-ps2exe -ErrorAction SilentlyContinue)) { try { Import-Module ps2exe -ErrorAction Stop } catch { } }
    if (-not (Get-Command Invoke-ps2exe -ErrorAction SilentlyContinue)) {
        Write-Host 'ps2exe nije instaliran - napravljen je samo .ps1. Za .exe jednom pokreni: Install-Module ps2exe -Scope CurrentUser' -ForegroundColor Yellow
    } else {
        $exePath = [IO.Path]::ChangeExtension($Izlaz, '.exe')
        $p = @{ inputFile = $Izlaz; outputFile = $exePath; noConsole = $true; STA = $true; title = 'Cer IT'; product = 'Cer IT'
                company = 'CEROVO d.o.o.'; description = 'Cer IT - alati za Pantheon ERP'; version = $verExe }
        # ikonica: izabrana u Podesavanjima (%APPDATA%\CerIT\ikona.ico), inace podrazumijevana (resursi\CerIT.ico)
        $ico = $null
        foreach ($cand in @($(if ($env:APPDATA) { Join-Path $env:APPDATA 'CerIT\ikona.ico' }), (Join-Path $root 'resursi\CerIT.ico'))) {
            if ($cand -and (Test-Path -LiteralPath $cand)) { $ico = $cand; break }
        }
        if ($ico) { $p['iconFile'] = $ico; Write-Host "  ikonica .exe: $ico" }
        Invoke-ps2exe @p
        if (-not (Test-Path -LiteralPath $exePath)) { throw "ps2exe nije napravio $exePath." }
        Write-Host ("Cer IT {0}: .exe -> {1} ({2:N0} KB)" -f $ver, $exePath, (([IO.FileInfo]$exePath).Length / 1KB)) -ForegroundColor Green
    }
}
