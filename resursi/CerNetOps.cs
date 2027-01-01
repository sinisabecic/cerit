// Cer IT 4.20.0 - gasenje / restart racunara na mrezi i provjera njegovog naziva (36-Racunari-radnje.ps1).
// Prevodi se i na serveru (Windows PowerShell 5.1, C# 5), pa bez novijih mogucnosti jezika.
// Nalog se koristi samo za mrezu (LOGON32_LOGON_NEW_CREDENTIALS = runas /netonly): lozinka nije ni u jednoj komandnoj liniji.
using System;
using System.Runtime.InteropServices;

public static class CerNetOps
{
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern bool LogonUserW(string user, string domain, string pass, int type, int provider, out IntPtr token);
    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool ImpersonateLoggedOnUser(IntPtr token);
    [DllImport("advapi32.dll", SetLastError = true)]
    static extern bool RevertToSelf();
    [DllImport("kernel32.dll")]
    static extern bool CloseHandle(IntPtr h);
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern bool InitiateSystemShutdownExW(string machine, string message, uint seconds, bool force, bool reboot, uint reason);
    [DllImport("advapi32.dll", SetLastError = true, CharSet = CharSet.Unicode)]
    static extern bool AbortSystemShutdownW(string machine);
    [DllImport("netapi32.dll", CharSet = CharSet.Unicode)]
    static extern int NetWkstaGetInfo(string server, int level, out IntPtr buf);
    [DllImport("netapi32.dll")]
    static extern int NetApiBufferFree(IntPtr buf);
    [StructLayout(LayoutKind.Sequential, CharSet = CharSet.Unicode)]
    struct WkstaInfo100 { public int Platform; public string Name; public string Domain; public int Major; public int Minor; }

    public const int WrongName = -2;
    static bool Same(string a, string b)
    {
        if (string.IsNullOrEmpty(b)) return true;
        if (string.IsNullOrEmpty(a)) return false;
        int n = 15;                                       // NetBIOS naziv je skracen na 15 znakova
        if (a.Length > n) a = a.Substring(0, n);
        if (b.Length > n) b = b.Substring(0, n);
        return string.Equals(a, b, StringComparison.OrdinalIgnoreCase);
    }
    // op: "off", "restart", "abort". Vraca 0 (uspjeh), WrongName ili Win32 gresku; name = stvarni naziv racunara na toj adresi.
    public static int Run(string op, string host, string user, string domain, string pass, string expected, string message, int seconds, bool force, out string name)
    {
        name = "";
        IntPtr tok;
        if (!LogonUserW(user, string.IsNullOrEmpty(domain) ? "." : domain, pass, 9, 3, out tok)) return Marshal.GetLastWin32Error();
        try
        {
            if (!ImpersonateLoggedOnUser(tok)) return Marshal.GetLastWin32Error();
            try
            {
                string m = "\\\\" + host;
                IntPtr buf;
                int rc = NetWkstaGetInfo(m, 100, out buf);
                if (rc != 0) return rc;
                try { name = ((WkstaInfo100)Marshal.PtrToStructure(buf, typeof(WkstaInfo100))).Name; } finally { NetApiBufferFree(buf); }
                if (!Same(name, expected)) return WrongName;
                bool ok = op == "abort" ? AbortSystemShutdownW(m)
                                        : InitiateSystemShutdownExW(m, message, (uint)seconds, force, op == "restart", 0x80040001u);
                return ok ? 0 : Marshal.GetLastWin32Error();
            }
            finally { RevertToSelf(); }
        }
        finally { CloseHandle(tok); }
    }
}
