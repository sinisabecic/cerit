<#
    Cer IT - prevod uredjivaca koda: AvalonEdit (MIT, https://github.com/icsharpcode/AvalonEdit, verzija 6.3.2) + CerKod.cs
    -> resursi\CerKod.dll.gz. Potrebno samo kad se mijenja CerKod.cs, Stil.xaml ili Xml.xshd - Build.bat ga ne poziva.

    git clone --depth 1 https://github.com/icsharpcode/AvalonEdit C:\Temp\AvalonEdit
    pwsh.exe -NoProfile -ExecutionPolicy Bypass -File .\alati\editor\Build-Editor.ps1 -AvalonEdit C:\Temp\AvalonEdit
    -Wpf: folder sa sklopovima WPF-a (podrazumijevano folder PowerShella 7.6 za Windows).
#>
param([Parameter(Mandatory = $true)][string]$AvalonEdit, [string]$Wpf = $PSHOME)
$ErrorActionPreference = 'Stop'
$root = Split-Path -Parent (Split-Path -Parent $PSScriptRoot)
$src = Join-Path $AvalonEdit 'ICSharpCode.AvalonEdit'
foreach ($d in 'Microsoft.CodeAnalysis.dll', 'Microsoft.CodeAnalysis.CSharp.dll') { Add-Type -Path (Join-Path $PSHOME $d) }
$po = [Microsoft.CodeAnalysis.CSharp.CSharpParseOptions]::Default.WithLanguageVersion([Microsoft.CodeAnalysis.CSharp.LanguageVersion]::Latest).WithPreprocessorSymbols([string[]]@('TRACE'))
$trees = New-Object 'System.Collections.Generic.List[Microsoft.CodeAnalysis.SyntaxTree]'
$files = @(Get-ChildItem -LiteralPath $src -Recurse -Filter *.cs | Where-Object { $_.FullName -notmatch '[\\/]obj[\\/]' } | Sort-Object FullName | ForEach-Object { $_.FullName }) + @(Join-Path $PSScriptRoot 'CerKod.cs')
foreach ($f in $files) { $trees.Add([Microsoft.CodeAnalysis.CSharp.CSharpSyntaxTree]::ParseText([IO.File]::ReadAllText($f), $po, [IO.Path]::GetFileName($f), [Text.Encoding]::UTF8)) }
$refs = New-Object 'System.Collections.Generic.List[Microsoft.CodeAnalysis.MetadataReference]'; $have = @{}
foreach ($f in @(Get-ChildItem -LiteralPath $Wpf -Filter *.dll)) {
    if ($f.Name -match '^(pwsh|Microsoft\.CodeAnalysis|mscorlib_)') { continue }
    try { $n = [Reflection.AssemblyName]::GetAssemblyName($f.FullName).Name } catch { continue }
    if ($have[$n]) { continue }
    $have[$n] = $true; $refs.Add([Microsoft.CodeAnalysis.MetadataReference]::CreateFromFile($f.FullName))
}
$co = [Microsoft.CodeAnalysis.CSharp.CSharpCompilationOptions]::new([Microsoft.CodeAnalysis.OutputKind]::DynamicallyLinkedLibrary).WithOptimizationLevel('Release').WithAllowUnsafe($true).WithDeterministic($true)
$c = [Microsoft.CodeAnalysis.CSharp.CSharpCompilation]::Create('CerKod', $trees, $refs, $co)
$rd = New-Object 'System.Collections.Generic.List[Microsoft.CodeAnalysis.ResourceDescription]'
foreach ($x in @(@('CerKod.Xml.xshd', (Join-Path $PSScriptRoot 'Xml.xshd')), @('CerKod.Stil.xaml', (Join-Path $PSScriptRoot 'Stil.xaml')),
                 @('ICSharpCode.AvalonEdit.Highlighting.Resources.ModeV2.xsd', (Join-Path $src 'Highlighting/Resources/ModeV2.xsd')))) {
    $p = $x[1]; $rd.Add([Microsoft.CodeAnalysis.ResourceDescription]::new($x[0], [Func[IO.Stream]]({ [IO.File]::OpenRead($p) }.GetNewClosure()), $true))
}
$ms = [IO.MemoryStream]::new()
$r = $c.Emit($ms, $null, $null, $null, $rd, $null, [Threading.CancellationToken]::None)
if (-not $r.Success) { @($r.Diagnostics | Where-Object { $_.Severity -eq 'Error' }) | Select-Object -First 20 | ForEach-Object { Write-Host "$_" -ForegroundColor Red }; throw 'Prevod nije uspio.' }
$out = Join-Path $root 'resursi/CerKod.dll.gz'
$fs = [IO.File]::Create($out); $gz = New-Object IO.Compression.GZipStream($fs, [IO.Compression.CompressionLevel]::SmallestSize)
$gz.Write($ms.ToArray(), 0, [int]$ms.Length); $gz.Dispose(); $fs.Dispose()
Write-Host "OK  resursi\CerKod.dll.gz ($([Math]::Round((Get-Item $out).Length / 1KB)) KB, sklop $([Math]::Round($ms.Length / 1KB)) KB)" -ForegroundColor Green
