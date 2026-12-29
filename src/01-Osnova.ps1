
$CerStartWatch = [Diagnostics.Stopwatch]::StartNew()      # trajanje pokretanja (dnevnik %LOCALAPPDATA%\CerIT\pokretanje.log)

# ---------- Podrazumijevane vrijednosti (koriste se ako ih nema u config.ini) ----------
$DefaultLogin = ''                       # nalog se upisuje samo u config.ini ([Prijava] Nalog = DOMEN\korisnik)
$AppVersion   = '4.15.0'
$DefaultPath  = 'C:\Program Files\Microsoft SQL Server Management Studio 22\Release\Common7\IDE\SSMS.exe'
# 3.49.0: korisnik Pantheona za evidenciju izmjena (anUserIns / anUserChg) u upitima Cer IT-a: povezani korisnik prijave
# (Sifarnici - SQL prijave, dbo._CerIT_Prijave; Cer IT ga postavlja u SESSION_CONTEXT svake konekcije) ili prijava
# koja je i sama korisnik Pantheona
$CerUidSql = "ISNULL(CAST(SESSION_CONTEXT(N'CerIT.Korisnik') AS int), (SELECT TOP 1 anUserId FROM dbo.tPA_User WHERE acUserId = SUSER_SNAME()))"

# Kolone tabele Sesije (config.ini -> [Sesije] Kolone). Dostupne jos:
# 'PoslKomanda' (tacno vrijeme zadnje komande), 'CPU' (ukupan CPU korisnika), 'OtvTran' (otvorene transakcije).
$VisibleColumns = @('IdKorisnika', 'Korisnik', 'ImePrezime', 'KodOperatera', 'BrojSesija', 'Racunar',
                    'Aplikacija', 'Neaktivno')

Add-Type -AssemblyName PresentationFramework, PresentationCore, WindowsBase, System.Xaml, System.Data, System.Security
# ---------- 3.68.0: C# se prevodi jednom (brze pokretanje) ----------
# Add-Type u Windows PowerShellu 5.1 svaki put pokrece prevodilac (csc) - oko pola sekunde do nekoliko sekundi po bloku. Prevedeni
# DLL se cuva u %LOCALAPPDATA%\CerIT\kes (naziv tipa + hash koda, verzije PowerShella i .NET-a); sljedeci put se samo ucita. Promjena koda = novi
# hash = novi prevod; stari DLL istog tipa se brise (ako ga drugi pokrenuti proces ne drzi). Greska kesa = prevod u memoriji kao ranije.
$CerTypeStats = @{ Kes = 0; Prevod = 0; Ms = 0 }
function Add-CerType([string]$Name, [string]$Code, [string[]]$Refs = @()) {
    if ($Name -and ($Name -as [type])) { return }
    # 4.0.0: PowerShell 7 - kad se navedu reference (npr. WPF), Add-Type ne dodaje svoje osnovne (System.Runtime, System.Collections ...):
    # dodaju se referentni sklopovi iz $PSHOME\ref (osim istoimenih)
    if ($Refs.Count -and $PSVersionTable.PSEdition -eq 'Core') {
        $have = @($Refs | ForEach-Object { [IO.Path]::GetFileName([string]$_) })
        $Refs = @($Refs) + @(Get-ChildItem -LiteralPath (Join-Path $PSHOME 'ref') -Filter '*.dll' -ErrorAction SilentlyContinue | Where-Object { $have -notcontains $_.Name } | ForEach-Object { $_.FullName })
    }
    $sw = [Diagnostics.Stopwatch]::StartNew()
    try {
        $dir = $CerTypeDir
        if ($dir) {
            try {
                $sha = [System.Security.Cryptography.SHA256]::Create()
                $key = $Code + "`n" + ($Refs -join ';') + "`n" + [string]$PSVersionTable.PSVersion + "`n" + [string][Environment]::Version
                $h = ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($key))) -replace '-', '').Substring(0, 20)
                $safe = ($Name -replace '[^\w]', '_')
                $dll = Join-Path $dir ($safe + '-' + $h + '.dll')
                if (-not (Test-Path -LiteralPath $dll)) {
                    if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
                    $a = @{ TypeDefinition = $Code; OutputAssembly = $dll; OutputType = 'Library'; ErrorAction = 'Stop' }
                    if ($Refs.Count) { $a.ReferencedAssemblies = $Refs }
                    Add-Type @a
                    $CerTypeStats.Prevod++
                } else { $CerTypeStats.Kes++ }
                if (-not ($Name -as [type])) { Add-Type -Path $dll -ErrorAction Stop }
                if ($Name -as [type]) {
                    foreach ($old in @(Get-ChildItem -LiteralPath $dir -Filter ($safe + '-*.dll') -ErrorAction SilentlyContinue)) {
                        if ($old.FullName -ne $dll) { try { Remove-Item -LiteralPath $old.FullName -Force -ErrorAction Stop } catch { } }
                    }
                    return
                }
            } catch { }
        }
        if ($Name -as [type]) { return }
        $a = @{ TypeDefinition = $Code; ErrorAction = 'Stop' }
        if ($Refs.Count) { $a.ReferencedAssemblies = $Refs }
        Add-Type @a
        $CerTypeStats.Prevod++
    } finally { $CerTypeStats.Ms += $sw.ElapsedMilliseconds }
}
$CerTypeDir = $null
try { $tb0 = $env:LOCALAPPDATA; if (-not $tb0) { $tb0 = [IO.Path]::GetTempPath() }; $CerTypeDir = Join-Path $tb0 'CerIT\kes' } catch { }

# ---------- 4.0.0: Cer IT radi na PowerShellu 7.6+ (pwsh.exe, .NET 10) ----------
# Pokrenut u Windows PowerShellu 5.1 (ili starijem PowerShellu 7): ako je PowerShell 7.6+ instaliran, isti fajl se sam ponovo
# pokrene u njemu (bez konzole); inace poruka sa uputstvom za instalaciju. CERIT_RELAUNCH sprjecava petlju. Zato izvorni kod
# ostaje citljiv i za 5.1 (bez sintakse samo iz PowerShella 7 - provjerava Test-CerIT).
$CerNeedPs = [version]'7.6.0'
function Find-CerPwsh {
    $cands = New-Object System.Collections.ArrayList
    try {
        foreach ($k in @(Get-ChildItem -LiteralPath 'HKLM:\SOFTWARE\Microsoft\PowerShellCore\InstalledVersions' -ErrorAction Stop)) {
            $loc = [string](Get-ItemProperty -LiteralPath $k.PSPath -ErrorAction SilentlyContinue).InstallLocation
            if ($loc) { [void]$cands.Add((Join-Path $loc 'pwsh.exe')) }
        }
    } catch { }
    foreach ($b in @($env:ProgramFiles, $env:ProgramW6432)) { if ($b) { [void]$cands.Add((Join-Path $b 'PowerShell\7\pwsh.exe')) } }
    try { foreach ($gc in @(Get-Command 'pwsh.exe' -CommandType Application -All -ErrorAction Stop)) { [void]$cands.Add([string]$gc.Source) } } catch { }
    $best = $null; $bestV = $null
    foreach ($c in $cands) {
        if (-not $c -or -not (Test-Path -LiteralPath $c -PathType Leaf)) { continue }
        $v = $null
        try { $pv = [string][Diagnostics.FileVersionInfo]::GetVersionInfo($c).ProductVersion; if ($pv -match '^(\d+\.\d+\.\d+)') { $v = [version]$Matches[1] } } catch { }
        if ($null -eq $v -and $c -match '\\WindowsApps\\') { $v = $CerNeedPs }            # Microsoft Store (alias): verziju provjeri novi proces
        if ($null -ne $v -and $v -ge $CerNeedPs -and ($null -eq $bestV -or $v -gt $bestV)) { $best = $c; $bestV = $v }
    }
    return $best
}
if ($PSVersionTable.PSEdition -ne 'Core' -or $PSVersionTable.PSVersion -lt $CerNeedPs) {
    $relScript = $(if ($CerAppDir) { Join-Path $CerAppDir 'CerIT.ps1' } elseif ($PSCommandPath) { $PSCommandPath } else { '' })
    if (-not $env:CERIT_RELAUNCH -and $relScript -and (Test-Path -LiteralPath $relScript)) {
        $pw = Find-CerPwsh
        if ($pw) {
            try {
                $si = New-Object System.Diagnostics.ProcessStartInfo
                $si.FileName = $pw
                $si.Arguments = '-NoLogo -NoProfile -ExecutionPolicy Bypass -STA -WindowStyle Hidden -File "' + $relScript + '"'
                $si.UseShellExecute = $false; $si.CreateNoWindow = $true
                $si.WorkingDirectory = Split-Path -Parent $relScript
                $si.EnvironmentVariables['CERIT_RELAUNCH'] = '1'
                [void][System.Diagnostics.Process]::Start($si)
                exit 0
            } catch { }
        }
    }
    $nowPs = $(if ($PSVersionTable.PSEdition -ne 'Core') { "Windows PowerShell $($PSVersionTable.PSVersion)" } else { "PowerShell $($PSVersionTable.PSVersion)" })
    [void][System.Windows.MessageBox]::Show(
        "Cer IT $AppVersion radi na PowerShellu $CerNeedPs ili novijem (pwsh.exe, .NET 10). Pokrenut je $nowPs, a PowerShell $CerNeedPs+ nije pronađen.`n`n" +
        "Instalacija (kao administrator, jednom po računaru):`n    winget install --id Microsoft.PowerShell --source winget`nili MSI paket PowerShell 7.6 (LTS) sa Microsoftove stranice / preko GPO-a.`n`nPoslije instalacije ponovo pokreni Cer IT.",
        'Cer IT - potreban je PowerShell 7.6', 'OK', 'Warning')
    exit 1
}
Remove-Item -LiteralPath 'Env:CERIT_RELAUNCH' -ErrorAction SilentlyContinue
# pokrenuto iz CerIT.exe (pokretac 4.0.0): putanja .exe-a (config.ini pored njega, azuriranje, precica)
$CerExe = ''
try { if ($env:CERIT_EXE -and (Test-Path -LiteralPath $env:CERIT_EXE -PathType Leaf)) { $CerExe = [string]$env:CERIT_EXE } } catch { }
Remove-Item -LiteralPath 'Env:CERIT_EXE' -ErrorAction SilentlyContinue
# PowerShell 7: ConvertFrom-Json bi ISO datume pretvarao u DateTime - Cer IT ih cita kao tekst (kao u 5.1)
$PSDefaultParameterValues['ConvertFrom-Json:DateKind'] = 'String'

# Samo jedna pokrenuta instanca po Windows korisniku (da dvije kopije ne upisuju config.ini istovremeno)
$mutexNew = $false
$AppMutex = New-Object System.Threading.Mutex($true, 'Local\CEROVO.CerIT', [ref]$mutexNew)
if (-not $mutexNew) {
    [void][System.Windows.MessageBox]::Show('Cer IT je već pokrenut.', 'Cer IT', 'OK', 'Information')
    exit 0
}

# ---------- Win32 ----------
# NetOnly:        CreateProcessWithLogonW sa LOGON_NETCREDENTIALS_ONLY (pokretanje SSMS-a)
# NetCredContext: LogonUser(NEW_CREDENTIALS) + impersonacija niti (ImpersonateLoggedOnUser / RevertToSelf; 4.0.0 - .NET 10 nema
#                 WindowsIdentity.Impersonate) = /netonly za SqlClient konekcije
# WinChrome:      tamna naslovna traka (Windows 10/11) i boja naslovne trake (Windows 11)
Add-CerType 'WinChrome' @"
using System;
using System.IO;
using System.Runtime.InteropServices;
using System.ComponentModel;
using System.Security.Principal;

public static class NetOnly
{
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct STARTUPINFO
    {
        public int cb;
        public string lpReserved;
        public string lpDesktop;
        public string lpTitle;
        public int dwX, dwY, dwXSize, dwYSize, dwXCountChars, dwYCountChars, dwFillAttribute, dwFlags;
        public short wShowWindow, cbReserved2;
        public IntPtr lpReserved2, hStdInput, hStdOutput, hStdError;
    }

    [StructLayout(LayoutKind.Sequential)]
    struct PROCESS_INFORMATION
    {
        public IntPtr hProcess, hThread;
        public int dwProcessId, dwThreadId;
    }

    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern bool CreateProcessWithLogonW(
        string user, string domain, string password, int logonFlags,
        string appName, string cmdLine, int creationFlags, IntPtr env,
        string curDir, ref STARTUPINFO si, out PROCESS_INFORMATION pi);

    [DllImport("kernel32.dll")]
    static extern bool CloseHandle(IntPtr h);

    [DllImport("kernel32.dll")]
    public static extern IntPtr GetConsoleWindow();

    [DllImport("user32.dll")]
    public static extern bool ShowWindow(IntPtr hWnd, int nCmdShow);

    public static int Start(string user, string domain, string password, string exe, string args)
    {
        var si = new STARTUPINFO();
        si.cb = Marshal.SizeOf(si);
        PROCESS_INFORMATION pi;
        const int LOGON_NETCREDENTIALS_ONLY = 2;

        string cmd = "\"" + exe + "\"";
        if (!string.IsNullOrEmpty(args)) cmd += " " + args;

        bool ok = CreateProcessWithLogonW(
            user, domain, password, LOGON_NETCREDENTIALS_ONLY,
            null, cmd, 0, IntPtr.Zero,
            Path.GetDirectoryName(exe), ref si, out pi);

        if (!ok) throw new Win32Exception(Marshal.GetLastWin32Error());

        CloseHandle(pi.hProcess);
        CloseHandle(pi.hThread);
        return pi.dwProcessId;
    }
}

public sealed class NetCredContext : IDisposable
{
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern bool LogonUser(string user, string domain, string password,
                                 int logonType, int logonProvider, out IntPtr token);

    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool ImpersonateLoggedOnUser(IntPtr token);

    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool RevertToSelf();

    [DllImport("kernel32.dll")]
    static extern bool CloseHandle(IntPtr h);

    IntPtr token = IntPtr.Zero;
    bool active;

    public static NetCredContext Create(string user, string domain, string password)
    {
        var c = new NetCredContext();
        // 9 = LOGON32_LOGON_NEW_CREDENTIALS, 3 = LOGON32_PROVIDER_WINNT50
        if (!LogonUser(user, domain, password, 9, 3, out c.token))
            throw new Win32Exception(Marshal.GetLastWin32Error());
        // impersonacija vazi za ovu nit dok se ne pozove Dispose (u istoj niti)
        if (!ImpersonateLoggedOnUser(c.token))
        {
            int err = Marshal.GetLastWin32Error();
            CloseHandle(c.token); c.token = IntPtr.Zero;
            throw new Win32Exception(err);
        }
        c.active = true;
        return c;
    }

    public void Dispose()
    {
        if (active) { RevertToSelf(); active = false; }
        if (token != IntPtr.Zero) { CloseHandle(token); token = IntPtr.Zero; }
    }
}

public static class WinChrome
{
    [DllImport("dwmapi.dll")]
    static extern int DwmSetWindowAttribute(IntPtr hwnd, int attr, ref int value, int size);

    // captionBgr / textBgr = boje u COLORREF formatu (0x00BBGGRR). Greske se ignorisu (starije verzije Windowsa).
    public static void Apply(IntPtr hwnd, int dark, int captionBgr, int textBgr)
    {
        try
        {
            DwmSetWindowAttribute(hwnd, 20, ref dark, 4);          // tamna (1) / svijetla (0) naslovna traka
            DwmSetWindowAttribute(hwnd, 19, ref dark, 4);          // starije verzije Windows 10
            DwmSetWindowAttribute(hwnd, 35, ref captionBgr, 4);    // boja naslovne trake (Windows 11)
            DwmSetWindowAttribute(hwnd, 36, ref textBgr, 4);       // boja teksta naslova (Windows 11)
            int round = 2;
            DwmSetWindowAttribute(hwnd, 33, ref round, 4);         // zaobljeni uglovi (Windows 11)
        }
        catch { }
    }

    [DllImport("dwmapi.dll")]
    static extern int DwmExtendFrameIntoClientArea(IntPtr hwnd, ref MARGINS margins);

    [StructLayout(LayoutKind.Sequential)]
    public struct MARGINS { public int Left; public int Right; public int Top; public int Bottom; }

    // Efekat stakla (Windows 11): type 2 = Mica, 3 = Akril (zamucenje), 0 = iskljuceno. Naslovna traka u boji sistema
    // (da se vidi staklo), okvir prosiren preko cijelog prozora. Vraca false ako Windows to ne podrzava.
    public static bool Backdrop(IntPtr hwnd, int dark, int type)
    {
        try
        {
            DwmSetWindowAttribute(hwnd, 20, ref dark, 4);
            DwmSetWindowAttribute(hwnd, 19, ref dark, 4);
            int round = 2;
            DwmSetWindowAttribute(hwnd, 33, ref round, 4);
            int def = -1;                                          // DWMWA_COLOR_DEFAULT
            DwmSetWindowAttribute(hwnd, 35, ref def, 4);
            DwmSetWindowAttribute(hwnd, 36, ref def, 4);
            int all = (type > 0) ? -1 : 0;
            MARGINS m = new MARGINS();
            m.Left = all; m.Right = all; m.Top = all; m.Bottom = all;
            DwmExtendFrameIntoClientArea(hwnd, ref m);
            int t = (type > 0) ? type : 1;                         // 1 = bez efekta
            int hr = DwmSetWindowAttribute(hwnd, 38, ref t, 4);    // DWMWA_SYSTEMBACKDROP_TYPE (Windows 11 22H2+)
            if (hr != 0 && type > 0)
            {
                int on = 1;
                hr = DwmSetWindowAttribute(hwnd, 1029, ref on, 4); // Windows 11 21H2: samo Mica
            }
            if (hr != 0 && type == 0)
            {
                int off = 0;
                DwmSetWindowAttribute(hwnd, 1029, ref off, 4);
                hr = 0;
            }
            return hr == 0;
        }
        catch { return false; }
    }

    // macOS izgled prozora (3.34.0): pomjeranje prozora misem iz trake aplikacije (i iz uvecanog prozora,
    // uz Aero Snap) i debljina okvira koju Windows dodaje oko uvecanog prozora (piksela ekrana).
    [DllImport("user32.dll")]
    static extern bool ReleaseCapture();

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern IntPtr SendMessage(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam);

    [DllImport("user32.dll")]
    static extern int GetSystemMetrics(int index);

    public static void DragWindow(IntPtr hwnd)
    {
        try
        {
            ReleaseCapture();
            SendMessage(hwnd, 0xA1, (IntPtr)2, IntPtr.Zero);         // WM_NCLBUTTONDOWN, HTCAPTION
        }
        catch { }
    }

    public static int FrameSize()
    {
        try { return GetSystemMetrics(32) + GetSystemMetrics(92); }  // SM_CXSIZEFRAME + SM_CXPADDEDBORDER
        catch { return 8; }
    }

    // 3.70.0 (jedan prozor): bez animacije pojavljivanja / skrivanja - prelazak sa stranice na stranicu bez treptanja
    public static void NoTransitions(IntPtr hwnd)
    {
        try { int on = 1; DwmSetWindowAttribute(hwnd, 3, ref on, 4); }   // DWMWA_TRANSITIONS_FORCEDISABLED
        catch { }
    }

    // obavjestenje (3.34.3): ne pojavljuje se u Alt+Tab i klik na njega ne oduzima fokus prozoru u kome se radi
    [DllImport("user32.dll")]
    static extern int GetWindowLong(IntPtr hwnd, int index);

    [DllImport("user32.dll")]
    static extern int SetWindowLong(IntPtr hwnd, int index, int value);

    public static void NoActivateTool(IntPtr hwnd)
    {
        try
        {
            int ex = GetWindowLong(hwnd, -20);                          // GWL_EXSTYLE
            SetWindowLong(hwnd, -20, ex | 0x80 | 0x08000000);           // WS_EX_TOOLWINDOW | WS_EX_NOACTIVATE
        }
        catch { }
    }

    // 3.71.0 (jedan prozor): prozor modula postaje dio (child) prozora Pocetne - stranica u istom prozoru, bez trake zadataka
    [DllImport("user32.dll")]
    static extern IntPtr SetParent(IntPtr child, IntPtr parent);

    [DllImport("user32.dll")]
    static extern bool SetWindowPos(IntPtr hwnd, IntPtr after, int x, int y, int cx, int cy, uint flags);

    [DllImport("user32.dll")]
    static extern IntPtr SetFocus(IntPtr hwnd);

    public static bool MakeChild(IntPtr child, IntPtr parent)
    {
        try
        {
            int st = GetWindowLong(child, -16);                                       // GWL_STYLE
            st &= ~(unchecked((int)0x80000000) | 0x00C00000 | 0x00040000 | 0x00080000 | 0x00020000 | 0x00010000);  // POPUP CAPTION THICKFRAME SYSMENU MIN MAX
            st |= 0x40000000 | 0x04000000;                                           // WS_CHILD | WS_CLIPSIBLINGS
            SetWindowLong(child, -16, st);
            int ex = GetWindowLong(child, -20);
            ex &= ~(0x00040000 | 0x00000100 | 0x00000001 | 0x80);                    // APPWINDOW WINDOWEDGE DLGMODALFRAME TOOLWINDOW
            ex |= 0x00010000;                                                        // WS_EX_CONTROLPARENT
            SetWindowLong(child, -20, ex);
            if (SetParent(child, parent) == IntPtr.Zero) return false;
            SetWindowPos(child, IntPtr.Zero, 0, 0, 0, 0, 0x0001 | 0x0002 | 0x0004 | 0x0010 | 0x0020);   // NOSIZE NOMOVE NOZORDER NOACTIVATE FRAMECHANGED
            return true;
        }
        catch { return false; }
    }

    // polozaj u pikselima unutar prozora Pocetne; i na vrh (ispred prethodne stranice)
    public static void PlaceChild(IntPtr child, int x, int y, int w, int h)
    {
        try { SetWindowPos(child, IntPtr.Zero, x, y, Math.Max(1, w), Math.Max(1, h), 0x0010); } catch { }      // NOACTIVATE, HWND_TOP
    }

    public static void FocusHwnd(IntPtr hwnd)
    {
        try { SetFocus(hwnd); } catch { }
    }
}
"@

# CerKeys (3.36.3; 4.8.2: i Ctrl+B - bocni meni): Ctrl+K na nivou niti, prije WPF-a - poruka WM_KEYDOWN se presretne u petlji poruka (ComponentDispatcher),
# pa precica radi bez obzira gdje je fokus u prozoru (i kad ga nema). PowerShell se poziva samo za Ctrl+K (ne za svaku poruku).
# Ako se ne prevede, ostaje Ctrl+K preko PreviewKeyDown prozora.
try {
    Add-CerType 'CerKeys' -Refs @([System.Windows.Interop.ComponentDispatcher].Assembly.Location) -Code @"
using System;
using System.Runtime.InteropServices;
using System.Windows.Interop;

public static class CerKeys
{
    [DllImport("user32.dll")] static extern short GetKeyState(int vk);
    public static Func<bool> CtrlK;                     // vraca true kad je precica iskoristena (taster ne ide dalje)
    public static Func<bool> CtrlB;                     // 4.8.2: skupi / prosiri bocni meni
    static bool _on;
    public static void Install()
    {
        if (_on) return;
        _on = true;
        ComponentDispatcher.ThreadPreprocessMessage += OnMessage;
    }
    static bool Down(int vk) { return (GetKeyState(vk) & 0x8000) != 0; }
    static void OnMessage(ref MSG msg, ref bool handled)
    {
        if (handled || msg.message != 0x0100) return;                                       // WM_KEYDOWN
        long k = msg.wParam.ToInt64();
        if (k != 0x4B && k != 0x42) return;                                                 // tasteri K i B
        if (!Down(0x11) || Down(0x12) || Down(0x10) || Down(0x5B) || Down(0x5C)) return;    // samo Ctrl (ne AltGr, Shift, Win)
        Func<bool> h = (k == 0x4B) ? CtrlK : CtrlB;
        if (h == null) return;
        try { if (h()) handled = true; } catch { }
    }
}
"@
} catch { }

# CerSnap (3.74.0): Windows 11 rasporedi prozora (snap layouts) na nasem dugmetu Uvecaj - WM_NCHITTEST nad dugmetom vrati
# HTMAXBUTTON; stranica jednog prozora (child) vrati HTTRANSPARENT, pa poruku dobije Pocetna. Klik (WM_NCLBUTTONUP) se pretvori
# u Click dugmeta (isti postupak kao misem), prelaz misem = Selector.IsSelected na dugmetu (stil CaptionButton). Ako se ne prevede,
# dugme radi kao do sada (bez menija rasporeda).
try {
    $wpfRefs = @([System.Windows.Window].Assembly.Location, [System.Windows.UIElement].Assembly.Location, [System.Windows.DependencyObject].Assembly.Location, [System.Xaml.XamlReader].Assembly.Location)
    Add-CerType 'CerSnap' -Refs $wpfRefs -Code @"
using System;
using System.Collections.Generic;
using System.Runtime.InteropServices;
using System.Windows;
using System.Windows.Controls.Primitives;
using System.Windows.Interop;

public static class CerSnap
{
    [DllImport("user32.dll")]
    static extern int GetWindowLong(IntPtr hwnd, int index);

    [StructLayout(LayoutKind.Sequential)]
    struct TME { public int cbSize; public int dwFlags; public IntPtr hwnd; public int dwHoverTime; }

    [DllImport("user32.dll")]
    static extern bool TrackMouseEvent(ref TME t);

    static readonly List<FrameworkElement> Btns = new List<FrameworkElement>();
    static readonly List<object> Keep = new List<object>();
    static readonly List<IntPtr> Hooked = new List<IntPtr>();
    static FrameworkElement hot;
    public static bool On = true;

    public static void Attach(Window w, FrameworkElement btn)
    {
        try
        {
            if (w == null || btn == null) return;
            if (!Btns.Contains(btn)) Btns.Add(btn);
            IntPtr h = new WindowInteropHelper(w).Handle;
            if (h == IntPtr.Zero || Hooked.Contains(h)) return;
            HwndSource src = HwndSource.FromHwnd(h);
            if (src == null) return;
            Hook hk = new Hook(btn);
            HwndSourceHook d = new HwndSourceHook(hk.Proc);
            Keep.Add(hk); Keep.Add(d); Hooked.Add(h);
            src.AddHook(d);
        }
        catch { }
    }

    static bool Over(FrameworkElement b, int x, int y)
    {
        try
        {
            if (b == null || !b.IsVisible || !b.IsEnabled || PresentationSource.FromVisual(b) == null) return false;
            Point p = b.PointFromScreen(new Point(x, y));
            return p.X >= 0 && p.Y >= 0 && p.X < b.ActualWidth && p.Y < b.ActualHeight;
        }
        catch { return false; }
    }

    static void SetHot(FrameworkElement b)
    {
        if (hot == b) return;
        try { if (hot != null) Selector.SetIsSelected(hot, false); } catch { }
        hot = b;
        try { if (hot != null) Selector.SetIsSelected(hot, true); } catch { }
    }

    sealed class Hook
    {
        readonly FrameworkElement own;
        public Hook(FrameworkElement b) { own = b; }

        public IntPtr Proc(IntPtr hwnd, int msg, IntPtr wParam, IntPtr lParam, ref bool handled)
        {
            if (!On) return IntPtr.Zero;
            try
            {
                bool child = (GetWindowLong(hwnd, -16) & 0x40000000) != 0;           // WS_CHILD
                if (msg == 0x0084)                                                     // WM_NCHITTEST
                {
                    long lp = lParam.ToInt64();
                    int x = (short)(lp & 0xFFFF); int y = (short)((lp >> 16) & 0xFFFF);
                    if (child)
                    {
                        if (Over(own, x, y)) { handled = true; return new IntPtr(-1); } // HTTRANSPARENT
                        return IntPtr.Zero;
                    }
                    FrameworkElement hit = null;
                    foreach (FrameworkElement b in Btns) { if (Over(b, x, y)) { hit = b; break; } }
                    SetHot(hit);
                    if (hit == null) return IntPtr.Zero;
                    TME t = new TME(); t.cbSize = Marshal.SizeOf(typeof(TME)); t.dwFlags = 0x02 | 0x10; t.hwnd = hwnd;   // TME_LEAVE | TME_NONCLIENT
                    TrackMouseEvent(ref t);
                    handled = true;
                    return new IntPtr(9);                                              // HTMAXBUTTON
                }
                if (child) return IntPtr.Zero;
                if (msg == 0x02A2) { SetHot(null); return IntPtr.Zero; }              // WM_NCMOUSELEAVE
                if (wParam.ToInt64() == 9 && hot != null)
                {
                    if (msg == 0x00A0 || msg == 0x00A1 || msg == 0x00A3) { handled = true; return IntPtr.Zero; }   // NCMOUSEMOVE, NCLBUTTONDOWN, NCLBUTTONDBLCLK
                    if (msg == 0x00A2)                                                 // WM_NCLBUTTONUP
                    {
                        handled = true;
                        ButtonBase bb = hot as ButtonBase;
                        if (bb != null) bb.RaiseEvent(new RoutedEventArgs(ButtonBase.ClickEvent, bb));
                        return IntPtr.Zero;
                    }
                }
            }
            catch { }
            return IntPtr.Zero;
        }
    }
}
"@
} catch { }

# ---------- 4.0.0: Cer IT na traci zadataka kao svoja aplikacija (ne kao "PowerShell 7") ----------
# Proces je sada pwsh.exe, pa Cer IT dobija svoj AppUserModelID; prozori nose i komandu za ponovno pokretanje (CerIT.exe), pa
# "Zakaci na traku zadataka" zakaci Cer IT, a ne pwsh. I precica na radnoj povrsini dobija isti ID (ista grupa na traci).
try {
    Add-CerType 'CerTaskbar' @'
using System;
using System.Runtime.InteropServices;
using System.Runtime.InteropServices.ComTypes;

public static class CerTaskbar
{
    [DllImport("shell32.dll", CharSet = CharSet.Unicode)]
    static extern int SetCurrentProcessExplicitAppUserModelID(string appId);

    [DllImport("shell32.dll")]
    static extern int SHGetPropertyStoreForWindow(IntPtr hwnd, ref Guid riid, [MarshalAs(UnmanagedType.Interface)] out IPropertyStore store);

    [DllImport("ole32.dll")]
    static extern int PropVariantClear(ref PropVariant pv);

    [StructLayout(LayoutKind.Sequential, Pack = 4)]
    public struct PropKey { public Guid Fmtid; public uint Pid; public PropKey(Guid g, uint p) { Fmtid = g; Pid = p; } }

    [StructLayout(LayoutKind.Explicit, Size = 24)]
    public struct PropVariant { [FieldOffset(0)] public ushort Vt; [FieldOffset(8)] public IntPtr Ptr; [FieldOffset(8)] public int Int; }

    [ComImport, Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99"), InterfaceType(ComInterfaceType.InterfaceIsIUnknown)]
    public interface IPropertyStore
    {
        [PreserveSig] int GetCount(out uint count);
        [PreserveSig] int GetAt(uint index, out PropKey key);
        [PreserveSig] int GetValue(ref PropKey key, out PropVariant value);
        [PreserveSig] int SetValue(ref PropKey key, ref PropVariant value);
        [PreserveSig] int Commit();
    }

    static readonly Guid AumFmt = new Guid("9F4C2855-9F79-4B39-A8D0-E1D42DE1D5F3");
    static readonly Guid IidStore = new Guid("886D8EEB-8CF2-4446-8D02-CDBA1DBDCF99");

    public static bool SetProcessId(string id)
    {
        try { return SetCurrentProcessExplicitAppUserModelID(id) == 0; } catch { return false; }
    }

    static void Put(IPropertyStore ps, uint pid, string val)
    {
        var k = new PropKey(AumFmt, pid);
        var v = new PropVariant();
        v.Vt = 31;                                            // VT_LPWSTR
        v.Ptr = Marshal.StringToCoTaskMemUni(val);
        try { ps.SetValue(ref k, ref v); } finally { PropVariantClear(ref v); }
    }

    // ID, komanda za ponovno pokretanje, ikona i naziv prozora na traci zadataka (prazna komanda = samo ID)
    public static bool SetWindow(IntPtr hwnd, string id, string relaunch, string icon, string name)
    {
        IPropertyStore ps = null;
        try
        {
            Guid iid = IidStore;
            if (SHGetPropertyStoreForWindow(hwnd, ref iid, out ps) != 0 || ps == null) return false;
            Put(ps, 5, id);                                   // PKEY_AppUserModel_ID
            if (!string.IsNullOrEmpty(relaunch))
            {
                Put(ps, 2, relaunch);                         // RelaunchCommand
                if (!string.IsNullOrEmpty(icon)) Put(ps, 3, icon);      // RelaunchIconResource
                Put(ps, 4, name);                             // RelaunchDisplayNameResource
            }
            ps.Commit();
            return true;
        }
        catch { return false; }
        finally { if (ps != null) Marshal.ReleaseComObject(ps); }
    }

    // .lnk: System.AppUserModel.ID (ista grupa na traci kao prozori)
    public static bool SetShortcutId(string lnk, string id)
    {
        object o = null;
        try
        {
            o = Activator.CreateInstance(Type.GetTypeFromCLSID(new Guid("00021401-0000-0000-C000-000000000046")));
            var pf = (IPersistFile)o;
            pf.Load(lnk, 2);                                  // STGM_READWRITE
            var ps = (IPropertyStore)o;
            Put(ps, 5, id);
            ps.Commit();
            pf.Save(lnk, true);
            return true;
        }
        catch { return false; }
        finally { if (o != null) Marshal.ReleaseComObject(o); }
    }
}
'@
    $CerAppId = 'CEROVO.CerIT'
    [void][CerTaskbar]::SetProcessId($CerAppId)
} catch { }

# Sakrij konzolu ako je ostala otvorena
$consoleWnd = [NetOnly]::GetConsoleWindow()
if ($consoleWnd -ne [IntPtr]::Zero) { [void][NetOnly]::ShowWindow($consoleWnd, 0) }
