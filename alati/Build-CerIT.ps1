<#
    Cer IT - sastavljanje izdanja: svi moduli iz src\ (redom) i resursi (xaml\, sql\, resursi\) u JEDAN fajl
    dist\CerIT.ps1 (i dist\CerIT.exe sa -Exe). Verzija nije u nazivu fajla: u aplikaciji je ($AppVersion), a .exe je ima i u
    svojstvima fajla (Detalji - Verzija fajla). Objava za ostale korisnike: Cer IT - Podesavanja - Verzija i azuriranje.

    Pokretanje (PowerShell 7.6, od 4.0.0), najlakse preko Build.bat:
        pwsh.exe -NoProfile -ExecutionPolicy Bypass -File .\alati\Build-CerIT.ps1
        pwsh.exe -NoProfile -ExecutionPolicy Bypass -File .\alati\Build-CerIT.ps1 -Exe
        pwsh.exe -NoProfile -ExecutionPolicy Bypass -File .\alati\Build-CerIT.ps1 -Izlaz C:\CerIT\CerIT.ps1
    -Exe: poslije .ps1 pravi i CerIT.exe pored njega - pokretac (4.0.0, alati\CerPokretac.cs, csc iz .NET Frameworka 4.x koji
          postoji na svakom Windowsu) sa ugradjenim CerIT.ps1; pokrece ga u PowerShellu 7.6 (pwsh.exe) bez konzole. ps2exe vise
          ne treba (njegov .exe uvijek radi u Windows PowerShellu 5.1).
    3.68.0 (brze pokretanje): izdanje je bez komentara (ostaju u src\), a resursi (XAML, SQL, C#, fontovi...) su u jednom
          sabijenom paketu na pocetku fajla (Get-CerPack) - fajl i .exe su oko trecinu manji, pa ih PowerShell i antivirus brze
          citaju. -Citljivo: kao do 3.67 (resursi kao here-string, sa komentarima) - za trazenje greske u izdanju.
          Ikonica: %APPDATA%\CerIT\ikona.ico (Podesavanja - Izgled), inace resursi\CerIT.ico. config.ini se koristi iz foldera u kome je .exe.
#>
[CmdletBinding()]
param([string]$Izlaz, [switch]$Exe, [switch]$Citljivo)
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
$pack = [ordered]@{}
$rx = [regex]"Get-Cer(Text|Base64) '([^']+)'"
foreach ($m in $mods) {
    $t = [IO.File]::ReadAllText($m.FullName, [Text.Encoding]::UTF8)
    $t = ($t -replace "`r?`n", "`r`n")
    $pos = 0
    foreach ($mm in $rx.Matches($t)) {
        [void]$sb.Append($t, $pos, $mm.Index - $pos)
        $rel = $mm.Groups[2].Value
        if ($mm.Groups[1].Value -eq 'Base64') {
            $p = Join-Path $root $rel
            if (-not (Test-Path -LiteralPath $p)) { throw "Nedostaje resurs '$rel'." }
            $b64 = [Convert]::ToBase64String([IO.File]::ReadAllBytes($p))
            if ($Citljivo) {
                $lines = for ($i = 0; $i -lt $b64.Length; $i += 120) { $b64.Substring($i, [Math]::Min(120, $b64.Length - $i)) }
                [void]$sb.Append("@'`r`n").Append(($lines -join "`r`n")).Append("`r`n'@")
            } else { $pack['64:' + $rel] = $b64; [void]$sb.Append("(Get-CerPack '64:$rel')") }
        } else {
            if ($Citljivo) { [void]$sb.Append("@'`r`n").Append((Read-CerResource $rel)).Append("`r`n'@") }
            else { $pack[$rel] = Read-CerResource $rel; [void]$sb.Append("(Get-CerPack '$rel')") }
        }
        $pos = $mm.Index + $mm.Length
        $nRes++
    }
    [void]$sb.Append($t, $pos, $t.Length - $pos)
}
$full = $sb.ToString()
$ver = $(if ($full -match "\`$AppVersion\s*=\s*'([^']+)'") { $Matches[1] } else { 'dev' })
if (-not $Citljivo) {
    # bez komentara (tokeni Comment; tekst u stringovima i here-stringovima ostaje), prazni redovi se sazimaju
    $tk = $null; $pe = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($full, [ref]$tk, [ref]$pe)
    if ($pe -and $pe.Count) { throw "Sastavljeni fajl ima sintaksnih gresaka: $($pe.Count) (prije uklanjanja komentara)." }
    $nf0 = ([regex]::Matches($full, '(?m)^\s*function\s+[\w-]+')).Count
    if (-not ('CerBuildStrip' -as [type])) {
        Add-Type -ReferencedAssemblies ([psobject].Assembly.Location) -TypeDefinition @'
using System;
using System.Text;
using System.Management.Automation.Language;
public static class CerBuildStrip {
    // komentari van; razmaci ispred komentara (van stringova) van; blok komentar <# #> postaje razmak ili isti broj novih redova
    public static string Strip(string src, Token[] tk) {
        StringBuilder cb = new StringBuilder(src.Length);
        int pos = 0;
        foreach (Token t in tk) {
            if (t.Kind != TokenKind.Comment) { continue; }
            cb.Append(src, pos, t.Extent.StartOffset - pos); pos = t.Extent.EndOffset;
            while (cb.Length > 0 && (cb[cb.Length - 1] == ' ' || cb[cb.Length - 1] == '\t')) { cb.Length--; }
            if (t.Text.StartsWith("<#")) {
                int nl = 0; foreach (char c in t.Text) { if (c == '\n') { nl++; } }
                if (nl > 0) { for (int i = 0; i < nl; i++) { cb.Append("\r\n"); } } else { cb.Append(' '); }
            }
        }
        cb.Append(src, pos, src.Length - pos);
        return cb.ToString();
    }
    // tekst tokena bez komentara i novih redova (za provjeru da je kod isti)
    public static string Seq(Token[] tk) {
        StringBuilder sb = new StringBuilder();
        foreach (Token t in tk) {
            if (t.Kind == TokenKind.Comment || t.Kind == TokenKind.NewLine || t.Kind == TokenKind.LineContinuation) { continue; }
            sb.Append(t.Text).Append('\u0001');
        }
        return sb.ToString();
    }
}
'@
    }
    $stripped = [CerBuildStrip]::Strip($full, $tk)
    # provjera: isti niz tokena (bez komentara i novih redova) kao prije uklanjanja komentara
    $tk2 = $null; $pe2 = $null
    [void][System.Management.Automation.Language.Parser]::ParseInput($stripped, [ref]$tk2, [ref]$pe2)
    if ($pe2 -and $pe2.Count) { throw "Poslije uklanjanja komentara fajl ima sintaksnih gresaka: $($pe2.Count)." }
    $q1 = [CerBuildStrip]::Seq($tk); $q2 = [CerBuildStrip]::Seq($tk2)
    if ($q1 -cne $q2) {
        $i = 0; $n = [Math]::Min($q1.Length, $q2.Length); while ($i -lt $n -and $q1[$i] -ceq $q2[$i]) { $i++ }
        throw "Uklanjanje komentara je promijenilo kod (oko: '$($q2.Substring([Math]::Max(0, $i - 60), [Math]::Min(120, $q2.Length - [Math]::Max(0, $i - 60))))')."
    }
    $full = $stripped
    $nf1 = ([regex]::Matches($full, '(?m)^\s*function\s+[\w-]+')).Count
    if ($nf1 -ne $nf0) { throw "Uklanjanje komentara je promijenilo broj funkcija ($nf0 -> $nf1)." }
    # resursi: jedan paket (UTF-8, naziv  0x01  sadrzaj  0x02), Deflate, base64 u redovima od 120 znakova
    $ptxt = New-Object System.Text.StringBuilder
    foreach ($k in $pack.Keys) { [void]$ptxt.Append($k).Append([char]1).Append($pack[$k]).Append([char]2) }
    $raw = [Text.Encoding]::UTF8.GetBytes($ptxt.ToString())
    $ms = New-Object IO.MemoryStream
    $ds = New-Object IO.Compression.DeflateStream($ms, [IO.Compression.CompressionLevel]::Optimal, $true)
    $ds.Write($raw, 0, $raw.Length); $ds.Dispose()
    $b64 = [Convert]::ToBase64String($ms.ToArray())
    $lines = for ($i = 0; $i -lt $b64.Length; $i += 120) { $b64.Substring($i, [Math]::Min(120, $b64.Length - $i)) }
    $head = "# Cer IT $ver - izdanje (Build-CerIT.ps1): bez komentara, resursi u sabijenom paketu. Izvorni kod i opisi: src\, xaml\, sql\, resursi\.`r`n" +
            "`$CerPackRaw = @'`r`n" + ($lines -join "`r`n") + "`r`n'@`r`n" +
            "`$CerPack = `$null`r`n" +
            "function Get-CerPack([string]`$rel) {`r`n" +
            "    if (`$null -eq `$script:CerPack) {`r`n" +
            "        `$ms = New-Object IO.MemoryStream(, [Convert]::FromBase64String(`$CerPackRaw))`r`n" +
            "        `$sr = New-Object IO.StreamReader((New-Object IO.Compression.DeflateStream(`$ms, [IO.Compression.CompressionMode]::Decompress)), [Text.Encoding]::UTF8)`r`n" +
            "        `$all = `$sr.ReadToEnd(); `$sr.Dispose()`r`n" +
            "        `$m = New-Object 'System.Collections.Generic.Dictionary[string,string]'`r`n" +
            "        foreach (`$e in `$all.Split([char]2)) { `$i = `$e.IndexOf([char]1); if (`$i -gt 0) { `$m[`$e.Substring(0, `$i)] = `$e.Substring(`$i + 1) } }`r`n" +
            "        `$script:CerPack = `$m`r`n" +
            "    }`r`n" +
            "    `$v = `$null`r`n" +
            "    if (-not `$script:CerPack.TryGetValue(`$rel, [ref]`$v)) { throw `"Cer IT: nedostaje resurs '`$rel'.`" }`r`n" +
            "    return `$v`r`n" +
            "}`r`n"
    $full = $head + $full
    Write-Host ("  resursi: {0} u paketu ({1:N0} KB -> {2:N0} KB), komentari uklonjeni" -f $pack.Count, ($raw.Length / 1KB), ($b64.Length / 1KB))
}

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

# -Exe: CerIT.exe - pokretac za PowerShell 7.6 (4.0.0): alati\CerPokretac.cs (C# 5) preveden csc-om iz .NET Frameworka 4.x,
# CerIT.ps1 ugradjen kao gzip resurs; verzija fajla = verzija aplikacije (objava je provjerava)
if ($Exe) {
    $csc = $null
    foreach ($fw in @('Framework64', 'Framework')) {
        if (-not $env:WINDIR) { break }
        $c0 = Join-Path $env:WINDIR "Microsoft.NET\$fw\v4.0.30319\csc.exe"
        if (Test-Path -LiteralPath $c0) { $csc = $c0; break }
    }
    if (-not $csc) {
        Write-Host 'csc.exe (.NET Framework 4.x, %WINDIR%\Microsoft.NET) nije pronadjen - napravljen je samo .ps1.' -ForegroundColor Yellow
    } else {
        $exePath = [IO.Path]::ChangeExtension($Izlaz, '.exe')
        $tmpB = Join-Path ([IO.Path]::GetTempPath()) ('CerIT-build-' + [guid]::NewGuid().ToString('N'))
        [void](New-Item -ItemType Directory -Path $tmpB -Force)
        try {
            $gzPath = Join-Path $tmpB 'CerIT.ps1.gz'
            $rawPs = [IO.File]::ReadAllBytes($Izlaz)
            $fsG = [IO.File]::Create($gzPath)
            try { $gzS = New-Object System.IO.Compression.GZipStream($fsG, [System.IO.Compression.CompressionLevel]::Optimal); try { $gzS.Write($rawPs, 0, $rawPs.Length) } finally { $gzS.Dispose() } } finally { $fsG.Dispose() }
            $csSrc = [IO.File]::ReadAllText((Join-Path $root 'alati\CerPokretac.cs'), [Text.Encoding]::UTF8).Replace('__VER4__', $verExe).Replace('__VER__', $ver)
            $csPath = Join-Path $tmpB 'CerPokretac.cs'
            [IO.File]::WriteAllText($csPath, $csSrc, $utf8Bom)
            # ikonica: izabrana u Podesavanjima (%APPDATA%\CerIT\ikona.ico), inace podrazumijevana (resursi\CerIT.ico)
            $ico = $null
            foreach ($cand in @($(if ($env:APPDATA) { Join-Path $env:APPDATA 'CerIT\ikona.ico' }), (Join-Path $root 'resursi\CerIT.ico'))) {
                if ($cand -and (Test-Path -LiteralPath $cand)) { $ico = $cand; break }
            }
            if ($ico) { Write-Host "  ikonica .exe: $ico" }
            $rsp = @('/nologo', '/target:winexe', '/platform:anycpu', '/optimize+', '/langversion:5', ('/out:"' + $exePath + '"'), ('/resource:"' + $gzPath + '",CerIT.ps1.gz'))
            if ($ico) { $rsp += ('/win32icon:"' + $ico + '"') }
            $rsp += ('"' + $csPath + '"')
            $rspPath = Join-Path $tmpB 'csc.rsp'
            [IO.File]::WriteAllLines($rspPath, [string[]]$rsp, (New-Object System.Text.UTF8Encoding($false)))
            if (Test-Path -LiteralPath $exePath) { Remove-Item -LiteralPath $exePath -Force }
            $cscOut = & $csc ('@' + $rspPath) 2>&1
            if ($LASTEXITCODE -ne 0 -or -not (Test-Path -LiteralPath $exePath)) { throw ("csc nije napravio CerIT.exe:`n" + (@($cscOut) -join "`n")) }
        } finally { Remove-Item -LiteralPath $tmpB -Recurse -Force -ErrorAction SilentlyContinue }
        $fvB = [string]([Diagnostics.FileVersionInfo]::GetVersionInfo($exePath).FileVersion)
        if ($fvB -ne $verExe) { throw "CerIT.exe ima verziju '$fvB', ocekivano $verExe." }
        Write-Host ("Cer IT {0}: .exe (pokretac za PowerShell 7.6) -> {1} ({2:N0} KB)" -f $ver, $exePath, (([IO.FileInfo]$exePath).Length / 1KB)) -ForegroundColor Green
    }
}
