// Cer IT - pokretac (4.0.0). CerIT.exe pokrece Cer IT u PowerShellu 7.6+ (pwsh.exe, .NET 10) bez konzole.
// Prevodi ga Build-CerIT.ps1 (csc iz .NET Frameworka 4.x, C# 5) - zamjena za ps2exe, koji uvijek radi u Windows PowerShellu 5.1.
//  - CerIT.ps1 je ugradjen kao resurs (gzip); raspakuje se u %LOCALAPPDATA%\CerIT\app\CerIT-<verzija>-<hash>.ps1 (provjera SHA-256
//    pri svakom pokretanju; stare verzije se brisu).
//  - pwsh.exe 7.6+: registar (MSI), Program Files, PATH, Microsoft Store (WindowsApps). Nema ga -> poruka sa uputstvom.
//  - Skripta se izvrsava kao jedan blok u globalnom opsegu (kao ranije u .exe-u), pa izvrsna politika ne smeta.
//    CERIT_EXE = putanja ovog .exe-a (config.ini pored njega, azuriranje, precica), CERIT_SCRIPT = raspakovana skripta.
//  - Ako se Cer IT u prvih 20 s ugasi sa greskom, pokretac pokaze poruku (dnevnik: %LOCALAPPDATA%\CerIT\pokretac.log).
using System;
using System.Collections.Generic;
using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Reflection;
using System.Runtime.InteropServices;
using System.Security.Cryptography;
using System.Text;
using Microsoft.Win32;

[assembly: AssemblyTitle("Cer IT")]
[assembly: AssemblyProduct("Cer IT")]
[assembly: AssemblyCompany("CEROVO d.o.o.")]
[assembly: AssemblyDescription("Cer IT - alati za Pantheon ERP")]
[assembly: AssemblyCopyright("CEROVO d.o.o.")]
[assembly: AssemblyVersion("__VER4__")]
[assembly: AssemblyFileVersion("__VER4__")]
[assembly: AssemblyInformationalVersion("__VER__")]

public static class CerPokretac
{
    const string AppVer = "__VER__";
    static readonly Version NeedPs = new Version(7, 6, 0);
    const string Caption = "Cer IT";

    [DllImport("user32.dll", CharSet = CharSet.Unicode)]
    static extern int MessageBoxW(IntPtr hWnd, string text, string caption, uint type);

    static void Msg(string text, bool warn)
    {
        MessageBoxW(IntPtr.Zero, text, Caption, warn ? 0x30u : 0x10u);   // MB_ICONWARNING / MB_ICONERROR
    }

    [STAThread]
    public static int Main(string[] args)
    {
        string exe = Process.GetCurrentProcess().MainModule.FileName;
        string baseDir = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        if (string.IsNullOrEmpty(baseDir)) baseDir = Path.GetTempPath();
        string cerDir = Path.Combine(baseDir, "CerIT");
        string errLog = Path.Combine(cerDir, "pokretac.log");
        string script;
        try { script = Extract(Path.Combine(cerDir, "app")); }
        catch (Exception ex)
        {
            Msg("Cer IT se ne moze pripremiti za pokretanje:\n\n" + ex.Message, false);
            return 2;
        }
        string pwsh = FindPwsh();
        if (pwsh == null)
        {
            Msg("Cer IT " + AppVer + " radi na PowerShellu " + NeedPs + " ili novijem (pwsh.exe, .NET 10), a on nije pronadjen na ovom racunaru.\n\n" +
                "Instalacija (kao administrator, jednom po racunaru):\n    winget install --id Microsoft.PowerShell --source winget\n" +
                "ili MSI paket PowerShell 7.6 (LTS) sa Microsoftove stranice / preko GPO-a.\n\nPoslije instalacije ponovo pokreni Cer IT.", true);
            return 1;
        }
        try { if (File.Exists(errLog)) File.Delete(errLog); } catch { }
        var si = new ProcessStartInfo(pwsh);
        si.Arguments = "-NoLogo -NoProfile -NonInteractive -STA -ExecutionPolicy Bypass -WindowStyle Hidden -Command \"" +
                       "try { . ([scriptblock]::Create([IO.File]::ReadAllText($env:CERIT_SCRIPT, [Text.Encoding]::UTF8))) } " +
                       "catch { try { [IO.File]::WriteAllText($env:CERIT_ERRLOG, ($_ | Out-String) + ($_.ScriptStackTrace), [Text.Encoding]::UTF8) } catch { }; exit 1 }\"";
        si.UseShellExecute = false;
        si.CreateNoWindow = true;
        si.WorkingDirectory = Path.GetDirectoryName(exe);
        si.EnvironmentVariables["CERIT_EXE"] = exe;
        si.EnvironmentVariables["CERIT_SCRIPT"] = script;
        si.EnvironmentVariables["CERIT_ERRLOG"] = errLog;
        Process p;
        try { p = Process.Start(si); }
        catch (Exception ex)
        {
            Msg("PowerShell 7.6 se ne moze pokrenuti (" + pwsh + "):\n\n" + ex.Message, false);
            return 3;
        }
        // prvih 20 s: ako se ugasi sa greskom koju je zapisao blok iznad, pokazi je (inace pokretac samo zavrsi)
        try
        {
            if (p != null && p.WaitForExit(20000) && p.ExitCode != 0 && File.Exists(errLog))
            {
                string t = File.ReadAllText(errLog, Encoding.UTF8).Trim();
                if (t.Length > 1500) t = t.Substring(0, 1500) + " ...";
                if (t.Length > 0) Msg("Cer IT se nije pokrenuo:\n\n" + t + "\n\nDnevnik: " + errLog, false);
                return 4;
            }
        }
        catch { }
        return 0;
    }

    // ugradjena skripta -> LOCALAPPDATA (isti sadrzaj se ne pise ponovo; izmijenjen fajl se zamijeni)
    static string Extract(string dir)
    {
        byte[] data;
        using (Stream rs = Assembly.GetExecutingAssembly().GetManifestResourceStream("CerIT.ps1.gz"))
        {
            if (rs == null) throw new InvalidOperationException("U CerIT.exe nema ugradjene skripte (CerIT.ps1.gz) - ponovo pokreni Build.bat.");
            using (var gz = new GZipStream(rs, CompressionMode.Decompress))
            using (var ms = new MemoryStream())
            {
                gz.CopyTo(ms);
                data = ms.ToArray();
            }
        }
        string hash = Hex(Sha(data));
        Directory.CreateDirectory(dir);
        string name = "CerIT-" + AppVer + "-" + hash.Substring(0, 12) + ".ps1";
        string path = Path.Combine(dir, name);
        bool ok = false;
        try { ok = File.Exists(path) && new FileInfo(path).Length == data.Length && Hex(Sha(File.ReadAllBytes(path))) == hash; } catch { ok = false; }
        if (!ok)
        {
            string tmp = path + "." + Guid.NewGuid().ToString("N") + ".tmp";
            File.WriteAllBytes(tmp, data);
            try { if (File.Exists(path)) File.Delete(path); File.Move(tmp, path); }
            catch { try { File.Delete(tmp); } catch { } if (!File.Exists(path)) throw; }
        }
        // stare raspakovane verzije (starije od 10 minuta)
        try
        {
            foreach (string f in Directory.GetFiles(dir, "CerIT-*"))
            {
                if (string.Equals(Path.GetFileName(f), name, StringComparison.OrdinalIgnoreCase)) continue;
                try { if ((DateTime.Now - File.GetLastWriteTime(f)).TotalMinutes > 10) File.Delete(f); } catch { }
            }
        }
        catch { }
        return path;
    }

    static byte[] Sha(byte[] b) { using (var s = SHA256.Create()) { return s.ComputeHash(b); } }
    static string Hex(byte[] b) { var sb = new StringBuilder(b.Length * 2); foreach (byte x in b) sb.Append(x.ToString("x2")); return sb.ToString(); }

    // najnoviji pwsh.exe >= 7.6
    static string FindPwsh()
    {
        var cands = new List<string>();
        foreach (RegistryView view in new RegistryView[] { RegistryView.Registry64, RegistryView.Registry32 })
        {
            try
            {
                using (RegistryKey hk = RegistryKey.OpenBaseKey(RegistryHive.LocalMachine, view))
                using (RegistryKey k = hk.OpenSubKey(@"SOFTWARE\Microsoft\PowerShellCore\InstalledVersions"))
                {
                    if (k == null) continue;
                    foreach (string sub in k.GetSubKeyNames())
                    {
                        using (RegistryKey v = k.OpenSubKey(sub))
                        {
                            string loc = v == null ? null : v.GetValue("InstallLocation") as string;
                            if (!string.IsNullOrEmpty(loc)) cands.Add(Path.Combine(loc, "pwsh.exe"));
                        }
                    }
                }
            }
            catch { }
        }
        foreach (string env in new string[] { "ProgramW6432", "ProgramFiles" })
        {
            string pf = Environment.GetEnvironmentVariable(env);
            if (!string.IsNullOrEmpty(pf)) cands.Add(Path.Combine(pf, @"PowerShell\7\pwsh.exe"));
        }
        string pathVar = Environment.GetEnvironmentVariable("PATH") ?? "";
        foreach (string d in pathVar.Split(';'))
        {
            try { if (d.Trim().Length > 0) cands.Add(Path.Combine(d.Trim().Trim('"'), "pwsh.exe")); } catch { }
        }
        string la = Environment.GetFolderPath(Environment.SpecialFolder.LocalApplicationData);
        if (!string.IsNullOrEmpty(la)) cands.Add(Path.Combine(la, @"Microsoft\WindowsApps\pwsh.exe"));
        string best = null; Version bestV = null; string store = null;
        foreach (string c in cands)
        {
            try
            {
                if (!File.Exists(c)) continue;
                Version v = null;
                try
                {
                    string pv = FileVersionInfo.GetVersionInfo(c).ProductVersion ?? "";
                    var m = System.Text.RegularExpressions.Regex.Match(pv, @"^(\d+)\.(\d+)\.(\d+)");
                    if (m.Success) v = new Version(int.Parse(m.Groups[1].Value), int.Parse(m.Groups[2].Value), int.Parse(m.Groups[3].Value));
                }
                catch { v = null; }
                if (v == null)
                {
                    if (c.IndexOf(@"\WindowsApps\", StringComparison.OrdinalIgnoreCase) >= 0 && store == null) store = c;   // alias iz Microsoft Store
                    continue;
                }
                if (v >= NeedPs && (bestV == null || v > bestV)) { best = c; bestV = v; }
            }
            catch { }
        }
        return best ?? store;
    }
}
