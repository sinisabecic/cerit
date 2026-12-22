# Cer IT - zamjena verzije. Pokrece je Cer IT pri azuriranju (u pozadini, bez konzole), iz %TEMP%\CerIT.
# Ceka da se Cer IT zatvori, prethodnu verziju cuva kao .bak, postavlja novu i ponovo pokrece aplikaciju.
# Napredak se vidi u malom prozoru u stilu aplikacije (3.34.3); ako WPF nije dostupan, sve radi isto, samo bez prozora.
# config.ini i ostali fajlovi u folderu aplikacije se ne diraju. Dnevnik: %TEMP%\CerIT\azuriranje.log
param([string]$Cfg)
$c = Get-Content -LiteralPath $Cfg -Raw -Encoding UTF8 | ConvertFrom-Json
function Write-Log([string]$m) { try { Add-Content -LiteralPath $c.Log -Value ('{0:yyyy-MM-dd HH:mm:ss}  {1}' -f (Get-Date), $m) -Encoding UTF8 } catch { } }

# ---------- prozorcic napretka ----------
$ui = @{ Win = $null; Bar = $null; Track = $null; Status = $null; Pct = $null; Frame = $null }
function Show-UpdUi {
    try {
        Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase
        $dark = [bool]$c.Dark
        $col = @{ BG = $(if ($dark) { '#F72C2C2E' } else { '#FAF6F6F7' }); STROKE = $(if ($dark) { '#33FFFFFF' } else { '#1F000000' })
                  TEXT = $(if ($dark) { '#F5F5F7' } else { '#1D1D1F' }); MUTED = $(if ($dark) { '#98989D' } else { '#6E6E73' })
                  TRACK = $(if ($dark) { '#3A3A3C' } else { '#E5E5EA' }); ACCENT = $(if ($c.Accent) { [string]$c.Accent } else { '#007AFF' }) }
        $xaml = @"
<Window xmlns="http://schemas.microsoft.com/winfx/2006/xaml/presentation" xmlns:x="http://schemas.microsoft.com/winfx/2006/xaml"
        Title="Azuriranje Cer IT-a" Width="440" SizeToContent="Height" WindowStyle="None" AllowsTransparency="True"
        Background="Transparent" ResizeMode="NoResize" WindowStartupLocation="CenterScreen" Topmost="True" ShowInTaskbar="True"
        FontFamily="Segoe UI" FontSize="13" UseLayoutRounding="True">
  <Border Margin="16,12,16,22" CornerRadius="14" Background="BG" BorderBrush="STROKE" BorderThickness="1" Padding="22,20,22,18">
    <Border.Effect>
      <DropShadowEffect BlurRadius="24" ShadowDepth="6" Direction="270" Opacity="0.28" Color="#000000"/>
    </Border.Effect>
    <StackPanel>
      <DockPanel>
        <Image x:Name="Ico" Width="44" Height="44" Margin="0,0,14,0" VerticalAlignment="Top"/>
        <StackPanel VerticalAlignment="Center">
          <TextBlock x:Name="Head" FontSize="15" FontWeight="SemiBold" Foreground="TEXT"/>
          <TextBlock x:Name="Ver" FontSize="12" Margin="0,2,0,0" Foreground="MUTED"/>
        </StackPanel>
      </DockPanel>
      <Grid x:Name="Track" Margin="0,18,0,0" Height="6">
        <Border CornerRadius="3" Background="TRACK"/>
        <Border x:Name="Bar" CornerRadius="3" Background="ACCENT" HorizontalAlignment="Left" Width="0"/>
      </Grid>
      <DockPanel Margin="0,10,0,0">
        <TextBlock x:Name="Pct" DockPanel.Dock="Right" FontSize="12" Margin="12,0,0,0" Foreground="MUTED"/>
        <TextBlock x:Name="Status" FontSize="12.5" Foreground="TEXT" TextWrapping="Wrap"/>
      </DockPanel>
    </StackPanel>
  </Border>
</Window>
"@
        foreach ($k in $col.Keys) { $xaml = $xaml.Replace('"' + $k + '"', '"' + $col[$k] + '"') }
        $w = [System.Windows.Markup.XamlReader]::Parse($xaml)
        $w.Title = 'Ažuriranje Cer IT-a'
        $w.FindName('Head').Text = 'Ažuriranje Cer IT-a'
        $w.FindName('Ver').Text = $(if ($c.Stara) { "Verzija $($c.Stara)  →  $($c.Verzija)" } else { "Verzija $($c.Verzija)" })
        if ($c.Fontovi -and (Test-Path -LiteralPath $c.Fontovi)) {
            try { $w.FontFamily = [System.Windows.Media.FontFamily]::new([Uri]::new(([string]$c.Fontovi).TrimEnd('\') + '\'), './#Inter, Segoe UI') } catch { }
        }
        if ($c.Icon -and (Test-Path -LiteralPath $c.Icon)) {
            try {
                $bi = New-Object System.Windows.Media.Imaging.BitmapImage
                $bi.BeginInit(); $bi.CacheOption = 'OnLoad'; $bi.UriSource = [Uri]::new([string]$c.Icon); $bi.EndInit(); $bi.Freeze()
                $w.FindName('Ico').Source = $bi
            } catch { }
        }
        $w.Add_MouseLeftButtonDown({ try { $this.DragMove() } catch { } })
        $ui.Win = $w; $ui.Bar = $w.FindName('Bar'); $ui.Track = $w.FindName('Track'); $ui.Status = $w.FindName('Status'); $ui.Pct = $w.FindName('Pct')
        $w.Show()
        Invoke-UiPump
    } catch { $ui.Win = $null; Write-Log "Prozor napretka nije prikazan: $($_.Exception.Message)" }
}
function Invoke-UiPump {
    if ($null -eq $ui.Win) { return }
    try {
        $ui.Frame = New-Object System.Windows.Threading.DispatcherFrame
        [void][System.Windows.Threading.Dispatcher]::CurrentDispatcher.BeginInvoke([System.Windows.Threading.DispatcherPriority]::Background, [System.Action]{ $ui.Frame.Continue = $false })
        [System.Windows.Threading.Dispatcher]::PushFrame($ui.Frame)
    } catch { }
}
function Wait-Ui([int]$ms) {
    $sw = [Diagnostics.Stopwatch]::StartNew()
    do { Invoke-UiPump; Start-Sleep -Milliseconds 30 } while ($sw.ElapsedMilliseconds -lt $ms)
}
function Set-UpdUi([double]$pct, [string]$text, [switch]$Err) {
    if ($null -eq $ui.Win) { return }
    try {
        $tw = $ui.Track.ActualWidth; if ($tw -le 0) { $tw = 360 }
        $to = $tw * [Math]::Max(0, [Math]::Min(100, $pct)) / 100
        $an = New-Object System.Windows.Media.Animation.DoubleAnimation($to, (New-Object System.Windows.Duration([TimeSpan]::FromMilliseconds(350))))
        $ui.Bar.BeginAnimation([System.Windows.FrameworkElement]::WidthProperty, $an)
        $ui.Pct.Text = ('{0:N0} %' -f $pct)
        if ($text) { $ui.Status.Text = $text }
        if ($Err) {
            $red = [System.Windows.Media.SolidColorBrush]::new([System.Windows.Media.ColorConverter]::ConvertFromString('#FF3B30'))
            $ui.Status.Foreground = $red; $ui.Bar.Background = $red
        }
    } catch { }
    Invoke-UiPump
}

Show-UpdUi
Set-UpdUi 8 'Čekam da se Cer IT zatvori...'
Write-Log "Azuriranje na verziju $($c.Verzija): cekam da se Cer IT zatvori (PID $($c.Pid))."
$swWait = [Diagnostics.Stopwatch]::StartNew()
while ((Get-Process -Id $c.Pid -ErrorAction SilentlyContinue) -and $swWait.Elapsed.TotalSeconds -lt 120) { Wait-Ui 100 }
if (Get-Process -Id $c.Pid -ErrorAction SilentlyContinue) {
    Write-Log 'Cer IT se nije zatvorio za 2 minuta - zamjena se ne radi.'
    Set-UpdUi 100 'Cer IT se nije zatvorio za 2 minuta - zamjena se ne radi, ostaje prethodna verzija.' -Err
    Wait-Ui 5000
    exit 1
}
Set-UpdUi 30 'Cer IT je zatvoren.'
$ok = $false
$skip = $false
if (-not (Test-Path -LiteralPath $c.New)) { Write-Log "Nova verzija nije preuzeta ($($c.New)) - ostaje prethodna."; $skip = $true }
for ($i = 1; $i -le 15 -and -not $ok -and -not $skip; $i++) {
    try {
        if (Test-Path -LiteralPath $c.Target) {
            Set-UpdUi 45 'Čuvam prethodnu verziju (.bak)...'
            Copy-Item -LiteralPath $c.Target -Destination $c.Backup -Force -ErrorAction Stop
        }
        Set-UpdUi 70 "Postavljam verziju $($c.Verzija)..."
        Move-Item -LiteralPath $c.New -Destination $c.Target -Force -ErrorAction Stop
        $ok = $true
    } catch {
        Write-Log "Pokusaj $i nije uspio: $($_.Exception.Message)"
        Set-UpdUi 60 "Fajl je još zauzet - pokušavam ponovo ($i od 15)..."
        Wait-Ui 1000
    }
}
if ($ok) {
    Write-Log "Postavljena je verzija $($c.Verzija): $($c.Target) (prethodna: $($c.Backup))."
    Set-UpdUi 88 "Pokrećem Cer IT $($c.Verzija)..."
} else {
    Write-Log 'Zamjena nije uspjela - ostaje prethodna verzija.'
    Set-UpdUi 100 'Zamjena nije uspjela - ostaje prethodna verzija. Detalji: %TEMP%\CerIT\azuriranje.log' -Err
    Wait-Ui 3500
}
try {
    $wd = Split-Path -Parent $c.Target
    if ($c.Args) {
        # Cer IT kao .ps1 u PowerShellu (pwsh.exe): bez konzole
        $si = New-Object System.Diagnostics.ProcessStartInfo
        $si.FileName = [string]$c.Run; $si.Arguments = [string]$c.Args; $si.WorkingDirectory = $wd
        $si.UseShellExecute = $false; $si.CreateNoWindow = $true
        [void][System.Diagnostics.Process]::Start($si)
    } else { Start-Process -FilePath $c.Run -WorkingDirectory $wd }
    Write-Log 'Cer IT je ponovo pokrenut.'
    if ($ok) { Set-UpdUi 100 "Gotovo - Cer IT $($c.Verzija) se pokreće." ; Wait-Ui 1800 }
} catch {
    Write-Log "Ponovno pokretanje nije uspjelo: $($_.Exception.Message)"
    Set-UpdUi 100 "Ponovno pokretanje nije uspjelo: $($_.Exception.Message)" -Err
    Wait-Ui 5000
}
try { if ($ui.Win) { $ui.Win.Close() } } catch { }
Remove-Item -LiteralPath $Cfg -Force -ErrorAction SilentlyContinue
