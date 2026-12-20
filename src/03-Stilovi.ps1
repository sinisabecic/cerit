
# =====================================================================
#  STILOVI (macOS izgled; boje dolaze iz teme - Set-WindowTheme)
#  3.34.3: ucitaju se JEDNOM u resurse WPF aplikacije, pa ih prozori ne parsiraju svaki put (brze pokretanje i
#  otvaranje dijaloga). Ako to ne uspije, umecu se u Window.Resources svakog prozora kao ranije (New-WpfWindow).
# =====================================================================
$stylesXaml = Get-CerText 'xaml\styles.xaml'
$SharedStyles = $false
$StylesMs = 0
try {
    $swSt = [Diagnostics.Stopwatch]::StartNew()
    # samo ako WPF aplikacija u ovom procesu jos ne postoji (npr. PowerShell ISE ima svoju - tada stilovi idu u svaki prozor)
    if ($null -eq [System.Windows.Application]::Current) {
        $cerApp = New-Object System.Windows.Application
        $cerApp.ShutdownMode = [System.Windows.ShutdownMode]::OnExplicitShutdown      # aplikaciju zatvara Exit-App, ne zadnji prozor
        $rdSt = [System.Windows.Markup.XamlReader]::Parse('<ResourceDictionary xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml">' + $stylesXaml + '</ResourceDictionary>')
        $cerApp.Resources.MergedDictionaries.Add($rdSt)
        $SharedStyles = $true
        $StylesMs = [int]$swSt.ElapsedMilliseconds
    }
} catch { $SharedStyles = $false }
