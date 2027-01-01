# =====================================================================
#  RACUNARI NA MREZI (4.18.0): koji su racunari i uredjaji trenutno upaljeni, po lokacijama (mrezama), sa nazivima.
#  * Mreze (lokacija + opseg) unosi korisnik u aplikaciji (dugme Mreze...), a cuvaju se samo u config.ini [Mreze] - u kodu
#    nema nijedne adrese. Opseg: 192.168.1.0/24 (od /16 do /32) ili 10.1.x.x.
#  * Upaljen = odgovara na ping, ili upravo radi u bazi Pantheona (sesija sa te adrese), ili se vidi u ARP tabeli (samo mreza u
#    kojoj je i ovaj racunar). Racunar koji ne odgovara ni na jedan nacin (firewall, sleep) se ne vidi - to nije isto sto i ugasen.
#  * Naziv racunara, po pouzdanosti: NetBIOS (sam racunar odgovori), sesija u bazi Pantheona (host_name), DNS, Active Directory.
#  * Veliki opseg (vise od 1.024 adrese): prvi put se provjeri cijeli, a segmenti (/24) u kojima je nesto nadjeno se pamte, pa se
#    sljedeci put skeniraju samo oni (i oni koje prijave Active Directory i Pantheon). Ponovo cijeli: prekidac Cijeli opseg.
#  * Samo cita: nista se ne upisuje ni na racunare ni u bazu; portovi se ne skeniraju. Skeniranje radi u pozadini (Prekini).
#  * Preko servera (4.19.0): mreze u kojima nije ovaj racunar moze da skenira server (npr. preko VPN-a je dostupan samo on).
#    Server i nalog su u config.ini [MrezaServer], lozinka sifrovana (DPAPI).
# =====================================================================
$mrezaXaml = Get-CerText 'xaml\mreza.xaml'
$mrezaSpisakXaml = Get-CerText 'xaml\mrezaSpisak.xaml'
$NetBigFrom = 1024                                                           # vise adresa od ovoga = veliki opseg (pamte se segmenti)
$NetKinds = @{ 'Računar' = '#2E9D4F'; 'Uređaj' = '#8A8F98'; 'Ugašen' = '#E5484D' }
$sqlNetSess = Get-CerText 'sql\MrezaSesije.sql'

# ---------- mreze: citanje i provjera unosa ----------
function ConvertTo-NetIp([long]$n) { return ('{0}.{1}.{2}.{3}' -f (($n -shr 24) -band 255), (($n -shr 16) -band 255), (($n -shr 8) -band 255), ($n -band 255)) }
function ConvertFrom-NetIp([string]$s) {
    if ($s -notmatch '^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$') { return [long]-1 }
    $r = [long]0
    foreach ($i in 1..4) { $o = [int]$Matches[$i]; if ($o -gt 255) { return [long]-1 }; $r = $r * 256 + $o }
    return $r
}
# '192.168.1.0/24', '10.1.x.x', '10.1.*.*' -> @{ Ok; Cidr; From; To; Count; Msg } (From / To = prva i zadnja adresa uredjaja)
function ConvertTo-NetRange([string]$text) {
    $t = ($text -replace '\s', '').ToLowerInvariant()
    $bits = -1
    if ($t -match '^(.+)/(\d{1,2})$') { $t = $Matches[1]; $bits = [int]$Matches[2] }
    if ($t -match '[x*]') {
        $p = @($t -split '\.')
        if ($p.Count -ne 4) { return @{ Ok = $false; Msg = "'$text' nije ispravna adresa" } }
        $fix = 0
        while ($fix -lt 4 -and $p[$fix] -match '^\d{1,3}$') { $fix++ }
        for ($i = $fix; $i -lt 4; $i++) { if ($p[$i] -notmatch '^[x*]+$') { return @{ Ok = $false; Msg = "'$text': x može biti samo na kraju (npr. 10.1.x.x)" } }; $p[$i] = '0' }
        $t = $p -join '.'
        if ($bits -lt 0) { $bits = $fix * 8 }
    }
    $n = ConvertFrom-NetIp $t
    if ($n -lt 0) { return @{ Ok = $false; Msg = "'$text' nije ispravna adresa" } }
    if ($bits -lt 0) { return @{ Ok = $false; Msg = "'$text': nedostaje veličina mreže (npr. /24)" } }
    if ($bits -lt 16 -or $bits -gt 32) { return @{ Ok = $false; Msg = "'$text': veličina mreže može biti od /16 do /32" } }
    $size = [long]1 -shl (32 - $bits)
    $net = $n - ($n % $size)
    $from = $net; $to = $net + $size - 1
    if ($bits -le 30) { $from++; $to-- }                                     # bez adrese mreze i broadcast adrese
    return @{ Ok = $true; Cidr = "$(ConvertTo-NetIp $net)/$bits"; From = $from; To = $to; Count = ($to - $from + 1); Msg = '' }
}
# jedan red spiska: 'Lokacija = 192.168.1.0/24' (izmedju moze i tab, |, ; ili samo razmak) -> @{ Ok; Name; Range; Msg } ili $null (prazan red)
function ConvertFrom-NetLine([string]$line) {
    $l = ($line -replace "`t", ' ').Trim()
    if (-not $l -or $l.StartsWith('#')) { return $null }
    if ($l -notmatch '^(?<n>.*?)[\s=|;:,]*(?<c>\d{1,3}\.[\dx*X]+\.[\dx*X]+\.[\dx*X]+(\s*/\s*\d{1,2})?)\s*$') { return @{ Ok = $false; Msg = "'$l': nema adrese mreže na kraju reda" } }
    $name = ($Matches['n'] -replace '[|"]', ' ' -replace '\s+', ' ').Trim(' ', '=', ';', ':', ',')
    $c = $Matches['c']
    $r = ConvertTo-NetRange $c
    if (-not $r.Ok) { return @{ Ok = $false; Msg = $r.Msg } }
    if (-not $name) { $name = $r.Cidr }
    if ($name.Length -gt 60) { $name = $name.Substring(0, 60).Trim() }
    return @{ Ok = $true; Name = $name; Range = $r; Msg = '' }
}
function New-NetItem([string]$name, $r, $segs) {
    return @{ Name = $name; Cidr = $r.Cidr; From = [long]$r.From; To = [long]$r.To; Count = [long]$r.Count; Big = ([long]$r.Count -gt $NetBigFrom); Segs = @($segs | Where-Object { $_ }) }
}
# ceo tekst -> @{ Items; Errors (tekst); Warn }
function ConvertFrom-NetText([string]$text) {
    $res = @{ Items = (New-Object System.Collections.ArrayList); Errors = (New-Object System.Collections.ArrayList); Warn = (New-Object System.Collections.ArrayList) }
    $i = 0
    foreach ($ln in ($text -split "`r?`n")) {
        $i++
        $x = ConvertFrom-NetLine $ln
        if ($null -eq $x) { continue }
        if (-not $x.Ok) { [void]$res.Errors.Add("Red ${i}: $($x.Msg)."); continue }
        foreach ($o in $res.Items) {
            if ($x.Range.From -le $o.To -and $x.Range.To -ge $o.From) { [void]$res.Warn.Add("Red ${i}: $($x.Name) se preklapa sa $($o.Name) - adresa se vodi pod prvom lokacijom."); break }
        }
        [void]$res.Items.Add((New-NetItem $x.Name $x.Range @()))
    }
    return $res
}
# config.ini [Mreze]: Mreza1 = Lokacija | 192.168.1.0/24 | zapamceni segmenti (samo veliki opseg)
function Import-NetCfg {
    $list = New-Object System.Collections.ArrayList
    if ($ini.ContainsKey('Mreze')) {
        $sec = $ini['Mreze']
        foreach ($k in @($sec.Keys | Where-Object { $_ -match '^Mreza\d{1,4}$' } | Sort-Object { [int](([string]$_).Substring(5)) })) {
            $p = @(([string]$sec[$k]) -split '\|' | ForEach-Object { $_.Trim() })
            if ($p.Count -lt 2) { continue }
            $r = ConvertTo-NetRange $p[1]
            if (-not $r.Ok) { Write-AuditLog "MREZA    config.ini [Mreze] $k nije ispravna - preskocena"; continue }
            $segs = @(); if ($p.Count -ge 3) { $segs = @($p[2] -split ',' | ForEach-Object { $_.Trim() } | Where-Object { $_ -match '^\d{1,3}\.\d{1,3}\.\d{1,3}$' }) }
            [void]$list.Add((New-NetItem $(if ($p[0]) { $p[0] } else { $r.Cidr }) $r $segs))
        }
    }
    return $list.ToArray()
}
function Save-NetCfg {
    $pairs = [ordered]@{}
    $i = 0
    foreach ($n in $state.Net.Nets) { $i++; $pairs["Mreza$i"] = "$($n.Name) | $($n.Cidr)" + $(if ($n.Big -and $n.Segs.Count) { ' | ' + ($n.Segs -join ',') } else { '' }) }
    return (Set-IniSection $IniFile 'Mreze' $pairs)
}

# ---------- skeniranje u pozadini (poseban runspace; rezultati stizu kroz red $q dok traje) ----------
# $q: @{ K = 'net'; Net } pocinje mreza; @{ K = 'host'; Net; Ip; N; Ms; Ttl; How }; @{ K = 'name'; Ip; Src; Name; Mac }; @{ K = 'mac'; Ip; Mac };
#     @{ K = 'info'; Src; Ok; Text }; @{ K = 'ad'; Name; Os; Desc }; @{ K = 'netend'; Net; Segs; Full }
$NetScanWorker = {
    param($nets, $opt, $ctl, $q)
    $ErrorActionPreference = 'Stop'
    $ipOf = { param([long]$n) '{0}.{1}.{2}.{3}' -f (($n -shr 24) -band 255), (($n -shr 16) -band 255), (($n -shr 8) -band 255), ($n -band 255) }
    $numOf = { param([string]$s) $r = [long]0; foreach ($o in $s.Split('.')) { $r = $r * 256 + [long]$o }; $r }
    $netOf = { param([long]$n) foreach ($x in $nets) { if ($n -ge $x.From -and $n -le $x.To) { return $x } }; return $null }
    $short = { param([string]$s) $h = $s.Trim().TrimEnd('.'); if ($h -match '^\d+\.\d+\.\d+\.\d+$') { return '' }; return ($h -split '\.')[0].ToUpperInvariant() }
    try { $wt = 0; $io = 0; [Threading.ThreadPool]::GetMinThreads([ref]$wt, [ref]$io); if ($wt -lt 128) { [void][Threading.ThreadPool]::SetMinThreads(128, [Math]::Max($io, 32)) } } catch { }
    $seen = @{}                                                              # broj adrese -> $true (upaljen)
    $dns = New-Object System.Collections.ArrayList                           # @{ T = Task; Ip; Kind = 'ptr' | 'fwd'; Name }
    $adOf = @{}                                                              # adresa (tekst) -> naziv iz AD-a (preko DNS-a)
    $hint = @{}                                                              # segmenti a.b.c iz AD-a / Pantheona
    $sess = @{}                                                              # adresa (broj) -> sesija Pantheona
    $udp = $null
    $nbMsg = New-Object 'byte[]' 50                                          # NBSTAT upit (NetBIOS Node Status) za '*'
    $nbMsg[0] = 0x43; $nbMsg[1] = 0x49; $nbMsg[5] = 1; $nbMsg[12] = 0x20; $nbMsg[13] = 0x43; $nbMsg[14] = 0x4B
    for ($i = 15; $i -lt 45; $i++) { $nbMsg[$i] = 0x41 }
    $nbMsg[47] = 0x21; $nbMsg[49] = 1
    $nbPort = $(if ($opt.NbPort) { [int]$opt.NbPort } else { 137 })
    try {
        $udp = New-Object System.Net.Sockets.UdpClient ([System.Net.Sockets.AddressFamily]::InterNetwork)
        $udp.Client.Bind((New-Object System.Net.IPEndPoint ([System.Net.IPAddress]::Any), 0))
        $udp.Client.ReceiveBufferSize = 1048576
        try { [void]$udp.Client.IOControl(-1744830452, [byte[]](0, 0, 0, 0), $null) } catch { }     # Windows: zatvoren port ne prekida prijem
    } catch { $udp = $null }
    $sendNb = { param([string]$ip) if ($null -ne $udp) { try { [void]$udp.Send($nbMsg, $nbMsg.Length, $ip, $nbPort) } catch { } } }
    $nbAsk = @{}                                                             # kome je poslat NetBIOS upit, bez odgovora
    $recvNb = {
        while ($null -ne $udp) {
            try {
                if ($udp.Available -le 0) { break }
                $ep = New-Object System.Net.IPEndPoint ([System.Net.IPAddress]::Any), 0
                $b = $udp.Receive([ref]$ep)
                if ($b.Length -lt 57) { continue }
                $ip = $ep.Address.ToString(); $cnt = [int]$b[56]; $name = ''; $alt = ''
                for ($k = 0; $k -lt $cnt; $k++) {
                    $o = 57 + 18 * $k
                    if ($o + 18 -gt $b.Length) { break }
                    $nm = [Text.Encoding]::ASCII.GetString($b, $o, 15).Trim([char]0, ' ')
                    if ((($b[$o + 16] -band 0x80) -ne 0) -or -not $nm -or $nm -match '[^\x21-\x7e]') { continue }      # grupa (domen)
                    if ($b[$o + 15] -eq 0 -and -not $name) { $name = $nm } elseif ($b[$o + 15] -eq 0x20 -and -not $alt) { $alt = $nm }
                }
                if (-not $name) { $name = $alt }
                $mac = ''; $m = 57 + 18 * $cnt
                if ($m + 6 -le $b.Length) { $mac = [BitConverter]::ToString($b, $m, 6); if ($mac -eq '00-00-00-00-00-00') { $mac = '' } }
                [void]$nbAsk.Remove($ip)
                if ($name -or $mac) { $q.Enqueue(@{ K = 'name'; Ip = $ip; Src = 'NetBIOS'; Name = $name.ToUpperInvariant(); Mac = $mac }) }
            } catch { break }
        }
    }
    $recvDns = {
        for ($i = $dns.Count - 1; $i -ge 0; $i--) {
            $d = $dns[$i]
            if (-not $d.T.IsCompleted) { continue }
            $dns.RemoveAt($i)
            if ($d.T.Status -ne [Threading.Tasks.TaskStatus]::RanToCompletion) { $null = $d.T.Exception; continue }
            if ($d.Kind -eq 'ptr') {
                $h = & $short ([string]$d.T.Result.HostName)
                if ($h) { $q.Enqueue(@{ K = 'name'; Ip = $d.Ip; Src = 'DNS'; Name = $h; Mac = '' }) }
            } else {
                foreach ($a in @($d.T.Result)) {
                    if ($a.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork) { continue }
                    $ip = $a.ToString()
                    if ($adOf.ContainsKey($ip)) { continue }
                    $adOf[$ip] = $d.Name
                    $hint[$ip.Substring(0, $ip.LastIndexOf('.'))] = $true
                    $q.Enqueue(@{ K = 'name'; Ip = $ip; Src = 'AD'; Name = $d.Name; Mac = '' })
                }
            }
        }
    }
    # nadjen uredjaj: prijavi ga i zatrazi naziv (NetBIOS, DNS)
    $found = {
        param($net, [long]$n, $ms, $ttl, [string]$how)
        if ($seen.ContainsKey($n)) { return }
        $seen[$n] = $true
        $ip = & $ipOf $n
        $q.Enqueue(@{ K = 'host'; Net = $net.Id; Ip = $ip; N = $n; Ms = $ms; Ttl = $ttl; How = $how })
        & $sendNb $ip; $nbAsk[$ip] = 1
        try { [void]$dns.Add(@{ T = [System.Net.Dns]::GetHostEntryAsync($ip); Ip = $ip; Kind = 'ptr'; Name = '' }) } catch { }
    }

    # ---------- Active Directory i sesije Pantheona: svako u svom runspace-u (spor ili nedostupan server ne koci skeniranje) ----------
    $bg = @{ AdPs = $null; AdH = $null; SqPs = $null; SqH = $null }
    try {
        if ($opt.Ad) {
            $bg.AdPs = [PowerShell]::Create()
            [void]$bg.AdPs.AddScript({
                param($dom, $user, $pass)
                $de = $null
                if ($user -and $dom) { $de = New-Object System.DirectoryServices.DirectoryEntry("LDAP://$dom", "$dom\$user", $pass, [System.DirectoryServices.AuthenticationTypes]::Secure) }
                $ds = $(if ($null -ne $de) { New-Object System.DirectoryServices.DirectorySearcher($de) } else { New-Object System.DirectoryServices.DirectorySearcher })
                $ds.Filter = '(&(objectCategory=computer)(!(userAccountControl:1.2.840.113556.1.4.803:=2)))'
                $ds.PageSize = 500; $ds.ClientTimeout = [TimeSpan]::FromSeconds(20); $ds.ServerTimeLimit = [TimeSpan]::FromSeconds(20)
                foreach ($p in 'name', 'dnshostname', 'operatingsystem', 'description') { [void]$ds.PropertiesToLoad.Add($p) }
                $all = $ds.FindAll()
                try {
                    foreach ($r in $all) {
                        $g = { param($p) $v = $r.Properties[$p]; if ($null -ne $v -and $v.Count -gt 0) { [string]$v[0] } else { '' } }
                        @{ Name = (& $g 'name'); Dns = (& $g 'dnshostname'); Os = (& $g 'operatingsystem'); Desc = (& $g 'description') }
                    }
                } finally { $all.Dispose() }
            }.ToString()).AddArgument($opt.AdDomain).AddArgument($opt.AdUser).AddArgument($opt.Pass)
            $bg.AdH = $bg.AdPs.BeginInvoke()
        }
        if ($null -ne $opt.Conn) {
            $bg.SqPs = [PowerShell]::Create()
            [void]$bg.SqPs.AddScript({
                param($c, $auth, $encrypt, $sql)
                $ErrorActionPreference = 'Stop'
                $imp = $null; if (-not $auth.Sql) { $imp = [NetCredContext]::Create($auth.Name, $auth.Domain, $c.Pass) }
                try {
                    $b = New-Object System.Data.SqlClient.SqlConnectionStringBuilder
                    $b['Data Source'] = $c.Server; $b['Initial Catalog'] = $c.Database; $b['Application Name'] = 'CerIT (racunari na mrezi)'
                    $b['Pooling'] = $false; $b['Connect Timeout'] = 10; $b['Encrypt'] = [bool]$encrypt; $b['TrustServerCertificate'] = $true
                    if ($auth.Sql) { $b['Integrated Security'] = $false; $b['User ID'] = [string]$auth.User; $b['Password'] = [string]$c.Pass } else { $b['Integrated Security'] = $true }
                    $cn = New-Object System.Data.SqlClient.SqlConnection($b.ConnectionString)
                    try {
                        $cn.Open()
                        $cmd = $cn.CreateCommand(); $cmd.CommandText = $sql; $cmd.CommandTimeout = 20
                        $rd = $cmd.ExecuteReader()
                        try { while ($rd.Read()) { @{ Ip = [string]$rd['Ip']; Host = ([string]$rd['Racunar']).Trim(); User = ([string]$rd['Korisnik']).Trim() } } } finally { $rd.Close() }
                    } finally { $cn.Dispose() }
                } finally { if ($imp) { $imp.Dispose() } }
            }.ToString()).AddArgument($opt.Conn).AddArgument($opt.Auth).AddArgument($opt.Encrypt).AddArgument($opt.SessSql)
            $bg.SqH = $bg.SqPs.BeginInvoke()
        }
    } catch { $q.Enqueue(@{ K = 'info'; Src = 'AD'; Ok = $false; Text = $_.Exception.Message }) }
    $errOf = { param($e) $x = $e.Exception; while ($null -ne $x.InnerException) { $x = $x.InnerException }; $x.Message }
    $side = {                                                                # preuzmi zavrseno iz AD-a i Pantheona
        if ($null -ne $bg.AdH -and $bg.AdH.IsCompleted) {
            $ps = $bg.AdPs; $h = $bg.AdH; $bg.AdH = $null
            try {
                $o = @($ps.EndInvoke($h))
                if ($ps.Streams.Error.Count -and $o.Count -eq 0) { throw $ps.Streams.Error[0].Exception }
                foreach ($c in $o) {
                    $nm = ([string]$c.Name).ToUpperInvariant()
                    $q.Enqueue(@{ K = 'ad'; Name = $nm; Os = [string]$c.Os; Desc = [string]$c.Desc })
                    $d = $(if ($c.Dns) { [string]$c.Dns } else { [string]$c.Name })
                    try { [void]$dns.Add(@{ T = [System.Net.Dns]::GetHostAddressesAsync($d); Ip = ''; Kind = 'fwd'; Name = $nm }) } catch { }
                }
                $q.Enqueue(@{ K = 'info'; Src = 'AD'; Ok = $true; Text = [string]$o.Count })
            } catch { $q.Enqueue(@{ K = 'info'; Src = 'AD'; Ok = $false; Text = (& $errOf $_) }) }
            try { $ps.Dispose() } catch { }
        }
        if ($null -ne $bg.SqH -and $bg.SqH.IsCompleted) {
            $ps = $bg.SqPs; $h = $bg.SqH; $bg.SqH = $null
            try {
                $o = @($ps.EndInvoke($h))
                if ($ps.Streams.Error.Count -and $o.Count -eq 0) { throw $ps.Streams.Error[0].Exception }
                foreach ($c in $o) {
                    $ip = [string]$c.Ip
                    if ($ip -notmatch '^\d{1,3}(\.\d{1,3}){3}$') { continue }
                    $n = & $numOf $ip
                    if ($null -eq (& $netOf $n)) { continue }
                    if (-not $sess.ContainsKey($n)) { $sess[$n] = @{ Hosts = @{}; Users = [ordered]@{} } }
                    if ($c.Host) { $sess[$n].Hosts[$c.Host.ToUpperInvariant()] = $true }
                    if ($c.User) { $sess[$n].Users[$c.User] = $true }
                    $hint[$ip.Substring(0, $ip.LastIndexOf('.'))] = $true
                }
                foreach ($n in @($sess.Keys)) {
                    $s = $sess[$n]                                           # vise naziva sa jedne adrese (terminal server, NAT) - naziv se ne uzima
                    $q.Enqueue(@{ K = 'name'; Ip = (& $ipOf $n); Src = 'Pantheon'; Name = $(if ($s.Hosts.Count -eq 1) { [string]@($s.Hosts.Keys)[0] } else { '' }); Mac = ''; Users = (@($s.Users.Keys) -join ', ') })
                }
                $q.Enqueue(@{ K = 'info'; Src = 'Pantheon'; Ok = $true; Text = [string]$sess.Count })
            } catch { $q.Enqueue(@{ K = 'info'; Src = 'Pantheon'; Ok = $false; Text = (& $errOf $_) }) }
            try { $ps.Dispose() } catch { }
        }
    }
    $pump = { & $side; & $recvNb; & $recvDns }

    # ---------- ping: grupe od $opt.Par adresa odjednom ----------
    $par = [int]$opt.Par
    $pings = New-Object 'System.Net.NetworkInformation.Ping[]' $par
    for ($i = 0; $i -lt $par; $i++) { $pings[$i] = New-Object System.Net.NetworkInformation.Ping }
    $buf = New-Object 'byte[]' 32
    $pingAll = {                                                             # $ips = long[]; vraca one koji nisu odgovorili
        param($net, [long[]]$ips, [int]$tmo, [bool]$count)
        $miss = New-Object 'System.Collections.Generic.List[long]'
        for ($p = 0; $p -lt $ips.Length; $p += $par) {
            if ($ctl.Cancel) { break }
            $m = [Math]::Min($par, $ips.Length - $p)
            $ts = New-Object 'System.Threading.Tasks.Task[]' $m
            for ($i = 0; $i -lt $m; $i++) {
                try { $ts[$i] = $pings[$i].SendPingAsync([System.Net.IPAddress]::Parse((& $ipOf $ips[$p + $i])), $tmo, $buf) }
                catch { $ts[$i] = [System.Threading.Tasks.Task]::CompletedTask; $pings[$i] = New-Object System.Net.NetworkInformation.Ping }
            }
            try { [void][System.Threading.Tasks.Task]::WaitAll($ts, $tmo + 4000) } catch { }
            for ($i = 0; $i -lt $m; $i++) {
                $n = $ips[$p + $i]; $t = $ts[$i]; $ok = $false
                if (-not $t.IsCompleted) { $pings[$i] = New-Object System.Net.NetworkInformation.Ping }      # ostao da visi: novi objekat
                elseif ($t.Status -eq [Threading.Tasks.TaskStatus]::RanToCompletion -and $t -is [System.Threading.Tasks.Task[System.Net.NetworkInformation.PingReply]]) {
                    $r = $t.Result
                    if ($r.Status -eq [System.Net.NetworkInformation.IPStatus]::Success) {
                        $ok = $true
                        & $found $net $n ([int]$r.RoundtripTime) $(if ($null -ne $r.Options) { [int]$r.Options.Ttl } else { 0 }) 'Ping'
                    }
                }
                if (-not $ok) { $miss.Add($n) }
            }
            if ($count) { $ctl.Done = [long]$ctl.Done + $m }
            & $pump
        }
        return , $miss.ToArray()
    }
    $arp = Get-Command 'Get-NetNeighbor' -ErrorAction SilentlyContinue
    $local = New-Object System.Collections.ArrayList                          # adrese ovog racunara (ARP vazi samo za njegovu mrezu)
    try {
        foreach ($nic in [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
            if ($nic.OperationalStatus -ne [System.Net.NetworkInformation.OperationalStatus]::Up) { continue }
            foreach ($u in $nic.GetIPProperties().UnicastAddresses) { if ($u.Address.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork) { [void]$local.Add((& $numOf $u.Address.ToString())) } }
        }
    } catch { }

    try {
        foreach ($net in @($nets | Sort-Object { if ($_.Big) { 1 } else { 0 } }, { $_.Id })) {          # velike mreze na kraju
            if ($ctl.Cancel) { break }
            if ($net.Via) { continue }                                       # ovu mrezu skenira server
            $ctl.Net = $net.Name; $ctl.Full = $false
            $q.Enqueue(@{ K = 'net'; Net = $net.Id })
            $full = $true
            $ips = $null
            if ($net.Big -and -not $opt.Full) {
                $w = [Diagnostics.Stopwatch]::StartNew()                     # sacekaj AD / Pantheon (najvise 6 s): oni znaju koji se segmenti koriste
                while (($null -ne $bg.AdH -or $null -ne $bg.SqH -or @($dns | Where-Object { $_.Kind -eq 'fwd' }).Count) -and $w.ElapsedMilliseconds -lt 6000 -and -not $ctl.Cancel) { & $pump; [Threading.Thread]::Sleep(50) }
                if (@($net.Segs).Count) {
                    $segs = @{}
                    foreach ($s in @($net.Segs)) { $segs[$s] = $true }
                    foreach ($s in @($hint.Keys)) { $b0 = & $numOf "$s.0"; if ($b0 + 255 -ge $net.From -and $b0 -le $net.To) { $segs[$s] = $true } }
                    $lst = New-Object 'System.Collections.Generic.List[long]'
                    foreach ($b0 in @($segs.Keys | ForEach-Object { & $numOf "$_.0" } | Sort-Object)) { for ($n = [Math]::Max($b0, $net.From); $n -le [Math]::Min($b0 + 255, $net.To); $n++) { $lst.Add($n) } }
                    $ips = $lst.ToArray(); $full = $false
                    $ctl.Total = [long]$ctl.Total - $net.Est + $ips.Length
                }
            }
            if ($null -eq $ips) {
                $ips = New-Object 'long[]' ([int]($net.To - $net.From + 1))
                for ($i = 0; $i -lt $ips.Length; $i++) { $ips[$i] = $net.From + $i }
                if ($net.Big) { $ctl.Total = [long]$ctl.Total - $net.Est + $ips.Length }
            }
            $ctl.Full = ($net.Big -and $full)
            $miss = & $pingAll $net $ips $(if ($net.Big -and $full) { [int]$opt.FastMs } else { [int]$opt.Ms }) $true
            if (-not $ctl.Cancel -and -not ($net.Big -and $full)) { [void](& $pingAll $net $miss ([int]$opt.Ms) $false) }      # drugi pokusaj (izgubljen paket)
            if ($ctl.Cancel) { break }
            # ARP: MAC adrese i uredjaji koji blokiraju ping - samo mreza u kojoj je ovaj racunar
            if (@($local | Where-Object { $_ -ge $net.From -and $_ -le $net.To }).Count -and $null -ne $arp) {
                try {
                    foreach ($a in @(& $arp -AddressFamily IPv4 -ErrorAction Stop)) {
                        if (-not $a.LinkLayerAddress -or $a.LinkLayerAddress -match '^(00-){5}00$|^(FF-){5}FF$|^01-00-5E') { continue }
                        $n = & $numOf ([string]$a.IPAddress)
                        if ($n -lt $net.From -or $n -gt $net.To) { continue }
                        if (-not $seen.ContainsKey($n) -and [string]$a.State -eq 'Reachable') { & $found $net $n $null 0 'ARP' }
                        if ($seen.ContainsKey($n)) { $q.Enqueue(@{ K = 'mac'; Ip = [string]$a.IPAddress; Mac = [string]$a.LinkLayerAddress }) }
                    }
                } catch { }
            }
            $segF = @{}
            foreach ($n in @($seen.Keys)) { if ($n -ge $net.From -and $n -le $net.To) { $s = & $ipOf $n; $segF[$s.Substring(0, $s.LastIndexOf('.'))] = $true } }
            $q.Enqueue(@{ K = 'netend'; Net = $net.Id; Segs = @($segF.Keys); Full = $full })
        }
        # ---------- nazivi koji jos nisu stigli (najvise 12 s); NetBIOS upit se ponavlja jednom ----------
        if (-not $ctl.Cancel) {
            $ctl.Net = ''; $ctl.Names = $true
            $w = [Diagnostics.Stopwatch]::StartNew(); $again = $false
            while (-not $ctl.Cancel -and $w.ElapsedMilliseconds -lt [int]$opt.NameMs) {
                & $pump
                if (-not $again -and $w.ElapsedMilliseconds -gt 700) { $again = $true; foreach ($ip in @($nbAsk.Keys)) { & $sendNb $ip } }
                if ($w.ElapsedMilliseconds -gt 2200 -and $dns.Count -eq 0 -and $null -eq $bg.AdH -and $null -eq $bg.SqH) { break }
                [Threading.Thread]::Sleep(60)
            }
            # ko radi u Pantheonu je upaljen i kad ne odgovara na ping
            foreach ($n in @($sess.Keys)) { if (-not $seen.ContainsKey($n)) { $x = & $netOf $n; if ($null -ne $x) { & $found $x ([long]$n) $null 0 'Pantheon' } } }
            $w.Restart()
            while (-not $ctl.Cancel -and $w.ElapsedMilliseconds -lt 1500 -and $sess.Count) { & $pump; [Threading.Thread]::Sleep(60) }
        }
        if ($null -ne $bg.AdH -and -not $ctl.Cancel) { $q.Enqueue(@{ K = 'info'; Src = 'AD'; Ok = $false; Text = 'ne odgovara' }) }
        if ($null -ne $bg.SqH -and -not $ctl.Cancel) { $q.Enqueue(@{ K = 'info'; Src = 'Pantheon'; Ok = $false; Text = 'ne odgovara' }) }
        return @{ Ok = $true; Error = '' }
    } catch { return @{ Ok = $false; Error = (& $errOf $_) } }
    finally {
        foreach ($p in $pings) { try { $p.Dispose() } catch { } }
        if ($null -ne $udp) { try { $udp.Dispose() } catch { } }
    }
}

# ---------- preko servera (4.19.0): mreze u kojima nije ovaj racunar skenira server na lokaciji (PowerShell Remoting, WinRM) ----------
# Na serveru se nista ne instalira i ne upisuje: isti $NetScanWorker se posalje i izvrsi tamo (Windows PowerShell 5.1), a rezultati
# stizu dok traje. Active Directory i baza Pantheona se i dalje citaju sa ovog racunara (nalog sa servera se za njih ne koristi).
$NetViaRemote = {
    param($worker, $nets, $opt)
    $ctl = [hashtable]::Synchronized(@{ Cancel = $false; Done = [long]0; Total = [long]$opt.Tot; Net = ''; Full = $false; Names = $false })
    $q = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
    $ps = [PowerShell]::Create()
    try {
        [void]$ps.AddScript($worker).AddArgument($nets).AddArgument($opt).AddArgument($ctl).AddArgument($q)
        $h = $ps.BeginInvoke()
        do {
            $fin = $h.IsCompleted; $m = $null
            while ($q.TryDequeue([ref]$m)) { $m }
            @{ K = 'prog'; Done = [long]$ctl.Done; Total = [long]$ctl.Total; Net = [string]$ctl.Net; Full = [bool]$ctl.Full; Names = [bool]$ctl.Names }
            if (-not $fin) { [Threading.Thread]::Sleep(250) }
        } while (-not $fin)
        $r = @($ps.EndInvoke($h))
        if ($r.Count -and -not $r[$r.Count - 1].Ok) { throw [string]$r[$r.Count - 1].Error }
    } finally { $ctl.Cancel = $true; if ($null -ne $ps) { $ps.Dispose() } }
}
$NetViaClient = {
    param($srvs, $remote, $worker, $nets, $opt, $ctl, $q)
    $errs = New-Object System.Collections.ArrayList
    foreach ($s in $srvs) {                                                  # 4.20.0: rezervni server - kad se prvi ne javi
        $ctl.Srv = [string]$s.Srv
        try {
            $cred = New-Object System.Management.Automation.PSCredential($s.User, (ConvertTo-SecureString $s.Pass -AsPlainText -Force))
            $so = New-PSSessionOption -OpenTimeout 15000 -NoMachineProfile
            Invoke-Command -ComputerName $s.Srv -Credential $cred -SessionOption $so -ScriptBlock ([scriptblock]::Create($remote)) -ArgumentList $worker, $nets, $opt -ErrorAction Stop | ForEach-Object {
                $ctl.Linked = $true
                if ($_.K -eq 'prog') { foreach ($k in 'Done', 'Total', 'Net', 'Full', 'Names') { $ctl[$k] = $_[$k] } } elseif ($_.K) { $q.Enqueue($_) }
            }
            return @{ Ok = $true; Errs = @() }
        } catch {
            $x = $_.Exception; $c = 0
            try { if ($null -ne $x.ErrorCode) { $c = [int]$x.ErrorCode } } catch { }
            [void]$errs.Add(@{ Srv = [string]$s.Srv; Error = [string]$x.Message; Code = $c })
            if ($ctl.Linked) { break }
        }
    }
    return @{ Ok = $false; Errs = $errs.ToArray() }
}
# greska veze -> @{ Text (za korisnika); Cmd (komanda koju treba pokrenuti) }
function Get-NetViaError([string]$srv, [string]$msg, [int]$code) {
    if ($code -eq 0x803380E4 -or $msg -match 'TrustedHosts') {
        return @{ Text = "Windows na ovom računaru ne dozvoljava prijavu na $srv dok se server ne upiše u pouzdane. Pokreni jednom u PowerShellu kao administrator:"
                  Cmd = "Start-Service WinRM; Set-Item WSMan:\localhost\Client\TrustedHosts -Value '$srv' -Concatenate -Force" }
    }
    if ($code -eq 1326 -or $msg -match 'user name or password|password is incorrect') { return @{ Text = 'Nalog ili lozinka nisu tačni. Nalog upiši kao DOMEN\korisnik (lokalni nalog servera: SERVER\korisnik).'; Cmd = '' } }
    if ($code -eq 5 -or $msg -match 'Access is denied') { return @{ Text = "Nalog nema pravo na PowerShell Remoting na serveru $srv (treba grupa Administrators ili Remote Management Users), ili lozinka nije tačna."; Cmd = '' } }
    if ($msg -match 'cannot be resolved|cannot find the computer|cannot complete the operation|time.?out|timed out|network path') { return @{ Text = "Server $srv se ne javlja. Provjeri VPN i adresu."; Cmd = '' } }
    return @{ Text = "Veza sa serverom ${srv}: $(($msg -replace '\s+', ' ').Trim())"; Cmd = '' }
}
# greske svih pokusanih servera -> jedan tekst i jedna komanda (TrustedHosts za sve servere odjednom)
function Join-NetViaErrors($errs) {
    $t = New-Object System.Collections.ArrayList; $c = ''; $raw = New-Object System.Collections.ArrayList
    foreach ($e in $errs) {
        $x = Get-NetViaError ([string]$e.Srv) ([string]$e.Error) ([int]$e.Code)
        [void]$t.Add($(if (@($errs).Count -gt 1 -and $e.Srv) { "$($e.Srv): $($x.Text)" } else { $x.Text })); [void]$raw.Add("$($e.Srv) $($e.Error)")
        if ($x.Cmd) { $c = $x.Cmd -replace "-Value '[^']*'", "-Value '$(@($errs | Where-Object { (Get-NetViaError ([string]$_.Srv) ([string]$_.Error) ([int]$_.Code)).Cmd } | ForEach-Object { $_.Srv }) -join ',')'" }
    }
    return @{ Text = ($t -join '  '); Cmd = $c; Raw = ($raw -join ' | ') }
}
function Import-NetVia {
    $g = { param($k) (Get-IniValue $ini 'MrezaServer' $k).Trim() }
    $v = @{ On = ((& $g 'Ukljuceno') -eq '1') }
    foreach ($n in '', '2') {
        $p = & $g "Lozinka${n}Sifrovana"
        $v["Server$n"] = & $g "Server$n"; $v["User$n"] = & $g "Nalog$n"; $v["Pass$n"] = $(if ($p) { [string](Unprotect-Password $p) } else { '' })
    }
    $p = & $g 'LozinkaRadnjeSifrovana'                                        # 4.20.1: nalog koji je administrator na racunarima
    $v.UserR = & $g 'NalogRadnje'; $v.PassR = $(if ($p) { [string](Unprotect-Password $p) } else { '' })
    return $v
}
function Save-NetVia($v) {
    $u = [ordered]@{ 'MrezaServer/Ukljuceno' = $(if ($v.On) { '1' } else { '0' }) }
    foreach ($n in '', '2') {
        $enc = ''; if ($v["Pass$n"]) { try { $enc = Protect-Password $v["Pass$n"] } catch { return $false } }
        $u["MrezaServer/Server$n"] = $v["Server$n"]; $u["MrezaServer/Nalog$n"] = $v["User$n"]; $u["MrezaServer/Lozinka${n}Sifrovana"] = $enc
    }
    $enc = ''; if ($v.PassR) { try { $enc = Protect-Password $v.PassR } catch { return $false } }
    $u['MrezaServer/NalogRadnje'] = $v.UserR; $u['MrezaServer/LozinkaRadnjeSifrovana'] = $enc
    return (Update-IniFile $IniFile $u)
}
# serveri redom kojim se pokusavaju; rezervni bez naloga koristi nalog prvog
function Get-NetSrvs($v) {
    if (-not $v.On -or -not $v.Server -or -not $v.User -or -not $v.Pass) { return @() }
    $r = @(@{ Srv = $v.Server; User = $v.User; Pass = $v.Pass })
    if ($v.Server2) { if (-not $v.User2) { $r += @{ Srv = $v.Server2; User = $v.User; Pass = $v.Pass } } elseif ($v.Pass2) { $r += @{ Srv = $v.Server2; User = $v.User2; Pass = $v.Pass2 } } }
    return $r
}
function Get-NetLocalIps {
    $r = New-Object System.Collections.ArrayList
    try {
        foreach ($nic in [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
            if ($nic.OperationalStatus -ne [System.Net.NetworkInformation.OperationalStatus]::Up) { continue }
            foreach ($u in $nic.GetIPProperties().UnicastAddresses) { if ($u.Address.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork) { [void]$r.Add((ConvertFrom-NetIp $u.Address.ToString())) } }
        }
    } catch { }
    return $r.ToArray()
}

# ---------- podaci tabele ----------
function New-NetTable {
    $t = New-Object System.Data.DataTable
    foreach ($c in 'Lokacija', 'IP', 'Naziv', 'Vrsta', 'Korisnik', 'Sistem', 'Opis', 'MAC', 'Izvor', 'Nadjen', 'Vrijeme', 'Boja', 'BojaBg', 'Stanje', '_Trazi') { [void]$t.Columns.Add($c, [string]) }
    [void]$t.Columns.Add('Odziv', [int]); [void]$t.Columns.Add('IpN', [long]); [void]$t.Columns.Add('Net', [int]); [void]$t.Columns.Add('Scan', [int])
    return , $t
}
# red tabele iz svega sto se zna o adresi (ping, NetBIOS, Pantheon, DNS, AD)
function Update-NetRow([string]$ip) {
    $s = $state.Net
    $h = $s.Hosts[$ip]
    if ($null -eq $h) { return }
    $nm = $s.Names[$ip]; if ($null -eq $nm) { $nm = @{} }
    $name = ''; $src = ''
    foreach ($k in 'NetBIOS', 'Pantheon', 'DNS', 'AD') { if ($nm[$k]) { $name = [string]$nm[$k]; $src = $k; break } }
    if (-not $name -and [string]$h.Row['Naziv']) { $name = [string]$h.Row['Naziv']; $src = 'ranije' }      # naziv sa prethodnog skeniranja, dok (ako) ne stigne nov
    $ad = $(if ($name) { $s.Ad[$name] } else { $null })
    if ($null -eq $ad -and $name.Length -eq 15) { foreach ($k in $s.Ad.Keys) { if ($k.StartsWith($name)) { $ad = $s.Ad[$k]; $name = $k; break } } }      # NetBIOS naziv je skracen na 15 znakova
    # Windows odgovara sa TTL 128 (umanjen za broj rutera), stampaci, kamere, ruteri i telefoni sa 64 ili 255
    $pc = ($null -ne $ad -or $nm.Sess -or ([int]$h.Ttl -gt 64 -and [int]$h.Ttl -le 128) -or ([int]$h.Ttl -eq 0 -and $nm['NetBIOS']))
    $r = $h.Row
    if ([string]$r['Naziv'] -and $src -ne 'ranije' -and $name -ne [string]$r['Naziv']) { $r['MAC'] = '' }      # adresu je dobio drugi racunar: stara MAC adresa ne vazi
    $r['Naziv'] = $name; $r['Izvor'] = $src; $r['Stanje'] = 'da'
    $r['Vrsta'] = $(if ($pc) { 'Računar' } else { 'Uređaj' })
    $r['Boja'] = $NetKinds[[string]$r['Vrsta']]; $r['BojaBg'] = Get-CerTint $r['Boja']
    $r['Korisnik'] = [string]$nm.Users
    $r['Sistem'] = $(if ($null -ne $ad) { [string]$ad.Os } else { '' }); $r['Opis'] = $(if ($null -ne $ad) { [string]$ad.Desc } else { '' })
    if ($nm.Mac) { $r['MAC'] = [string]$nm.Mac }
    $r['_Trazi'] = ConvertTo-CerSearch ((@('Lokacija', 'IP', 'Naziv', 'Korisnik', 'Sistem', 'Opis', 'MAC') | ForEach-Object { [string]$r[$_] }) -join ' ')
}
function Get-NetCounts {                                                     # Net -> @(racunara, uredjaja)
    $c = @{}
    foreach ($r in $state.Net.Table.Rows) {
        if ([string]$r['Vrsta'] -eq 'Ugašen') { continue }
        $k = [int]$r['Net']; if (-not $c.ContainsKey($k)) { $c[$k] = @(0, 0) }
        if ([string]$r['Vrsta'] -eq 'Računar') { $c[$k][0]++ } else { $c[$k][1]++ }
    }
    return $c
}
function Get-NetWord([int]$n, [string]$one, [string]$few, [string]$many) {     # 1 racunar, 2 racunara, 5 racunara
    $a = $n % 10; $b = $n % 100
    return "$n " + $(if ($a -eq 1 -and $b -ne 11) { $one } elseif ($a -ge 2 -and $a -le 4 -and ($b -lt 12 -or $b -gt 14)) { $few } else { $many })
}
function Format-NetCount($c) {
    if ($null -eq $c) { $c = @(0, 0) }
    return (Get-NetWord $c[0] 'računar' 'računara' 'računara') + $(if ($c[1]) { '  ·  ' + (Get-NetWord $c[1] 'uređaj' 'uređaja' 'uređaja') } else { '' })
}
# kartice lokacija: naziv i broj upaljenih; klik = samo ta lokacija (i Skeniraj tada skenira samo nju)
function Initialize-NetCards {
    $s = $state.Net
    $ntCards.Children.Clear(); $s.Cards = @{}
    $ids = @(-1) + @($s.Nets | ForEach-Object { $_.Id })
    foreach ($id in $ids) {
        $net = $(if ($id -ge 0) { $s.Nets[$id] } else { $null })
        $b = New-Object System.Windows.Controls.Primitives.ToggleButton
        $b.Style = $ntCards.FindResource('NetCard'); $b.Tag = $id
        $b.ToolTip = $(if ($null -eq $net) { 'Sve lokacije' } else { "$($net.Name)`n$($net.Cidr)  ·  $($net.Count.ToString('#,0', [Globalization.CultureInfo]::GetCultureInfo('de-DE'))) adresa$(if ($net.Big -and $net.Segs.Count) { "`nKoriste se segmenti: $($net.Segs -join ', ')" })" })
        $sp = New-Object System.Windows.Controls.StackPanel
        $t1 = New-Object System.Windows.Controls.TextBlock; $t1.Text = $(if ($null -eq $net) { 'Sve lokacije' } else { $net.Name }); $t1.FontWeight = 'SemiBold'; $t1.TextTrimming = 'CharacterEllipsis'
        $t2 = New-Object System.Windows.Controls.TextBlock; $t2.FontSize = 11.5; $t2.Margin = New-Object System.Windows.Thickness(0, 2, 0, 0)
        $t2.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, 'MutedBrush')
        [void]$sp.Children.Add($t1); [void]$sp.Children.Add($t2); $b.Content = $sp
        $b.Add_Click({ param($x, $e) $state.Net.Scope = [int]$x.Tag; Update-NetView })
        $s.Cards[$id] = @{ Btn = $b; Count = $t2 }
        [void]$ntCards.Children.Add($b)
    }
    if (-not $s.Cards.ContainsKey($s.Scope)) { $s.Scope = -1 }
}
function Update-NetView {
    $s = $state.Net
    $has = ($s.Nets.Count -gt 0)
    Show-Visible $ntEmpty (-not $has); Show-Visible $ntCardsBox $has; Show-Visible $ntGridBox $has
    $c = Get-NetCounts; $a = 0; $b = 0
    foreach ($k in $c.Keys) { $a += $c[$k][0]; $b += $c[$k][1] }
    foreach ($id in $s.Cards.Keys) {
        $s.Cards[$id].Btn.IsChecked = ($id -eq $s.Scope)
        $s.Cards[$id].Count.Text = $(if ($id -lt 0) { Format-NetCount @($a, $b) } elseif ($s.Busy -and $s.Wait.ContainsKey($id)) { $(if ($s.Active.ContainsKey($id)) { 'skeniram...' } else { 'čeka' }) }
                                     elseif (-not $s.Times.ContainsKey($id)) { 'nije skenirano' } else { Format-NetCount $c[$id] })
    }
    $eq = [ordered]@{ Lokacija = $(if ($s.Scope -ge 0) { $s.Nets[$s.Scope].Name } else { $null }); Vrsta = $(if ($ntPc.IsChecked -eq $true) { 'Računar' } elseif ($ntOff.IsChecked -eq $true) { 'Ugašen' } else { $null }); Stanje = $(if ($ntAll.IsChecked -eq $true) { 'da' } else { $null }) }
    try { Set-CerRowFilter $s.Table.DefaultView (Get-CerFilter $ntSearch.Text $eq) } catch { Set-CerRowFilter $s.Table.DefaultView '' }
    $ntCount.Text = "Prikazano: $($s.Table.DefaultView.Count)"
    $sc = $(if ($s.Scope -ge 0) { @($s.Nets[$s.Scope]) } else { @($s.Nets) })
    Show-Visible $ntFull ([bool]@($sc | Where-Object { $_.Big -and $_.Segs.Count }).Count)
    Show-Visible $ntStop $s.Busy; Show-Visible $ntScan (-not $s.Busy); Show-Visible $ntProgBox $s.Busy
    $ntScan.IsEnabled = ($has -and -not $s.Busy); $ntEdit.IsEnabled = -not $s.Busy
    $ntScanText.Text = $(if ($s.Scope -ge 0) { 'Skeniraj lokaciju' } else { 'Skeniraj sve' })
}

# ---------- pokretanje, napredak, kraj ----------
function Start-NetScan([switch]$Quiet) {
    $s = $state.Net
    if ($s.Busy -or $s.Nets.Count -eq 0) { return }
    $sc = $(if ($s.Scope -ge 0) { @($s.Nets[$s.Scope]) } else { @($s.Nets) })
    $full = ($ntFull.IsChecked -eq $true -and $ntFull.Visibility -eq 'Visible')
    $s.ScanId++; $s.Wait = @{}; $s.Active = @{}; $s.Info = @{}
    $tot = [long]0; $totV = [long]0; $arg = New-Object System.Collections.ArrayList
    $srvs = @(Get-NetSrvs $s.Via); $useVia = ($srvs.Count -gt 0); $loc = @(); if ($useVia) { $loc = @(Get-NetLocalIps) }
    foreach ($n in $sc) {
        $est = $(if ($n.Big -and $n.Segs.Count -and -not $full) { [long]254 * $n.Segs.Count } else { $n.Count })
        $isVia = ($useVia -and -not @($loc | Where-Object { $_ -ge $n.From -and $_ -le $n.To }).Count)      # mreza ovog racunara: direktno
        if ($isVia) { $totV += $est } else { $tot += $est }
        $s.Wait[$n.Id] = $true
        [void]$arg.Add(@{ Id = $n.Id; Name = $n.Name; From = $n.From; To = $n.To; Big = $n.Big; Segs = @($n.Segs); Est = $est; Via = $isVia })
    }
    $conn = Get-CerGsConn; $auth = Get-CerAuth
    $opt = @{ Par = 400; Ms = 1000; FastMs = 700; NameMs = 12000; Full = $full; Ad = $true; AdDomain = ''; AdUser = ''; Pass = ''; Conn = $conn; Auth = $auth; Encrypt = [bool]$SqlEncrypt; SessSql = $sqlNetSess }
    if (-not $auth.Sql -and $null -ne $conn -and $auth.Domain -and $auth.Name) { $opt.AdDomain = [string]$auth.Domain; $opt.AdUser = [string]$auth.Name; $opt.Pass = [string]$conn.Pass }
    if ($null -ne $state.NetOptTest) { foreach ($k in $state.NetOptTest.Keys) { $opt[$k] = $state.NetOptTest[$k] } }
    $s.Ctl = [hashtable]::Synchronized(@{ Cancel = $false; Done = [long]0; Total = $tot; Net = ''; Full = $false; Names = $false })
    $s.Q = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
    $s.Names = @{}
    $ps = [PowerShell]::Create()
    [void]$ps.AddScript($NetScanWorker.ToString()).AddArgument($arg.ToArray()).AddArgument($opt).AddArgument($s.Ctl).AddArgument($s.Q)
    $s.VPs = $null; $s.VH = $null; $s.VCtl = $null
    if ($totV -gt 0) {
        $vn = @(foreach ($x in $arg) { if ($x.Via) { $y = $x.Clone(); $y.Via = $false; $y } })
        $vo = @{ Par = $opt.Par; Ms = $opt.Ms; FastMs = $opt.FastMs; NameMs = $opt.NameMs; Full = $full; Ad = $false; Conn = $null; NbPort = $opt.NbPort; Tot = $totV }
        $s.VCtl = [hashtable]::Synchronized(@{ Done = [long]0; Total = $totV; Net = ''; Full = $false; Names = $false; Linked = $false; Srv = '' })
        $s.VPs = [PowerShell]::Create()
        [void]$s.VPs.AddScript($NetViaClient.ToString()).AddArgument([object[]]$srvs).AddArgument($NetViaRemote.ToString()).AddArgument($NetScanWorker.ToString()).AddArgument([object[]]$vn).AddArgument($vo).AddArgument($s.VCtl).AddArgument($s.Q)
        $s.VH = $s.VPs.BeginInvoke()
    }
    $s.Ps = $ps; $s.Sw = [Diagnostics.Stopwatch]::StartNew(); $s.H = $ps.BeginInvoke(); $s.Busy = $true
    Set-Msg $ntStatus '' 'muted' -NoToast
    Update-NetProgress; Update-NetView
    $s.Timer.Start()
}
function Stop-NetScan { $s = $state.Net; if ($s.Busy -and $null -ne $s.Ctl) { $s.Ctl.Cancel = $true; if ($null -ne $s.VPs -and -not $s.VH.IsCompleted) { try { [void]$s.VPs.BeginStop($null, $null) } catch { } }; $ntProgText.Text = 'Prekidam...' } }
function Format-NetTime([double]$sec) { if ($sec -lt 60) { return "$([int][Math]::Ceiling($sec)) s" }; return "$([int][Math]::Floor($sec / 60)) min $([int]($sec % 60)) s" }
function Update-NetProgress {
    $s = $state.Net; $c = $s.Ctl
    if ($null -eq $c -or $c.Cancel) { return }
    $v = $s.VCtl; $tot = [long]$c.Total; $done = [long]$c.Done; $pre = ''
    if ($null -ne $v) {
        $tot += [long]$v.Total; $done += [long]$v.Done
        if (-not $v.Linked -and -not $s.VH.IsCompleted) { $ntProg.Value = 0; $ntProgText.Text = "Povezujem se na server $($v.Srv)..."; return }
        if (-not $s.VH.IsCompleted) { $c = $v; $pre = 'Preko servera: ' }
    }
    $tot = [Math]::Max([long]1, $tot); $done = [Math]::Min($done, $tot)
    $ntProg.Value = 100.0 * $done / $tot
    if ($c.Names) { $ntProgText.Text = 'Tražim nazive računara...'; return }
    $el = $s.Sw.Elapsed.TotalSeconds
    $left = $(if ($c.Full -and $done -gt 2000) { "  ·  još oko $(Format-NetTime ($el / $done * ($tot - $done)))" } else { '' })
    $de = [Globalization.CultureInfo]::GetCultureInfo('de-DE')
    $ntProgText.Text = "$pre$(if ($c.Net) { $c.Net } else { 'Počinjem' })$(if ($c.Full) { ' - cijeli opseg' })  ·  $($done.ToString('#,0', $de)) od $($tot.ToString('#,0', $de)) adresa$left"
}
function Receive-NetResults([int]$max = 800) {
    $s = $state.Net; $n = 0; $m = $null
    while ($n -lt $max -and $s.Q.TryDequeue([ref]$m)) {
        $n++
        switch ($m.K) {
            'net' { $s.Active[[int]$m.Net] = $true }
            'host' {
                $ip = [string]$m.Ip; $h = $s.Hosts[$ip]
                if ($null -ne $h -and $m.How -eq 'Pantheon' -and [int]$h.Row['Scan'] -eq $s.ScanId) { continue }      # vec nadjen pingom (npr. preko servera)
                if ($null -eq $h) {
                    $r = $s.Table.NewRow()
                    $r['IP'] = $ip; $r['IpN'] = [long]$m.N; $r['Net'] = [int]$m.Net; $r['Lokacija'] = $s.Nets[[int]$m.Net].Name; $r['MAC'] = ''
                    $h = @{ Row = $r; New = $true }; $s.Hosts[$ip] = $h
                }
                $h.Ttl = [int]$m.Ttl
                $h.Row['Scan'] = $s.ScanId; $h.Row['Nadjen'] = [string]$m.How; $h.Row['Vrijeme'] = (Get-Date).ToString('dd.MM.yyyy. HH:mm')
                $h.Row['Odziv'] = $(if ($null -ne $m.Ms) { [int]$m.Ms } else { [System.DBNull]::Value })
                Update-NetRow $ip
                if ($h.New) { $h.New = $false; [void]$s.Table.Rows.Add($h.Row) }
            }
            'name' {
                $ip = [string]$m.Ip
                if (-not $s.Names.ContainsKey($ip)) { $s.Names[$ip] = @{} }
                $x = $s.Names[$ip]
                if ($m.Name) { $x[[string]$m.Src] = [string]$m.Name }
                if ($m.Mac) { $x.Mac = [string]$m.Mac }
                if ($m.Src -eq 'Pantheon') { $x.Sess = $true; $x.Users = [string]$m.Users }
                if ($m.Src -eq 'AD' -or $m.Src -eq 'Pantheon') {             # veliki opseg: i segment koji prijave AD / Pantheon se skenira sljedeci put
                    $n0 = ConvertFrom-NetIp $ip; $sg = $ip.Substring(0, $ip.LastIndexOf('.'))
                    foreach ($bn in $s.Nets) { if ($bn.Big -and $bn.Segs.Count -and $n0 -ge $bn.From -and $n0 -le $bn.To -and $bn.Segs -notcontains $sg) { $bn.Segs = @($bn.Segs) + $sg; $s.SegNew = $true } }
                }
                Update-NetRow $ip
            }
            'mac' { if (-not $s.Names.ContainsKey([string]$m.Ip)) { $s.Names[[string]$m.Ip] = @{} }; $s.Names[[string]$m.Ip].Mac = [string]$m.Mac; if ($s.Hosts.ContainsKey([string]$m.Ip)) { $s.Hosts[[string]$m.Ip].Row['MAC'] = [string]$m.Mac } }
            'ad' { $s.Ad[[string]$m.Name] = @{ Os = $m.Os; Desc = $m.Desc } }
            'info' { $s.Info[[string]$m.Src] = @{ Ok = [bool]$m.Ok; Text = [string]$m.Text }; if ($m.Src -eq 'AD') { foreach ($ip in @($s.Hosts.Keys)) { Update-NetRow $ip } } }
            'netend' {
                $id = [int]$m.Net; $s.Wait.Remove($id); $s.Active.Remove($id); $s.Times[$id] = Get-Date
                foreach ($ip in @($s.Hosts.Keys)) {                            # vise se ne odaziva: nije upaljen
                    $r = $s.Hosts[$ip].Row
                    if ([int]$r['Net'] -eq $id -and [int]$r['Scan'] -ne $s.ScanId) { $s.Table.Rows.Remove($r); $s.Hosts.Remove($ip) }
                }
                $net = $s.Nets[$id]
                if ($net.Big) {
                    $u = @(@($net.Segs) + @($m.Segs) | Where-Object { $_ } | Sort-Object { ConvertFrom-NetIp "$_.0" } -Unique)
                    if ($u.Count -ne @($net.Segs).Count) { $net.Segs = $u; $s.SegNew = $true }
                }
            }
        }
    }
    return $n
}
function Update-NetPoll {
    $s = $state.Net
    if (-not $s.Busy) { $s.Timer.Stop(); return }
    $fin = ($s.H.IsCompleted -and ($null -eq $s.VH -or $s.VH.IsCompleted))                                                  # prvo ovo, pa red: nista se ne izgubi na kraju
    $n = 0
    try { do { $k = Receive-NetResults; $n += $k } while ($fin -and $k -gt 0) } catch { Write-AuditLog "MREZA    obrada rezultata: $($_.Exception.Message)" }
    if (-not $fin) { Update-NetProgress; if ($n) { Update-NetView }; return }
    $s.Timer.Stop()
    $res = $null; $err = ''
    try { $o = $s.Ps.EndInvoke($s.H); if ($null -ne $o -and $o.Count) { $res = $o[$o.Count - 1] } } catch { $err = $_.Exception.Message }
    try { $s.Ps.Dispose() } catch { }
    $vErr = $null
    if ($null -ne $s.VPs) {
        $vr = $null
        try { $o = $s.VPs.EndInvoke($s.VH); if ($null -ne $o -and $o.Count) { $vr = $o[$o.Count - 1] } } catch { $vr = @{ Ok = $false; Errs = @(@{ Srv = ''; Error = $_.Exception.Message; Code = 0 }) } }
        if ($null -eq $vr) { $vr = @{ Ok = $false; Errs = @(@{ Srv = ''; Error = 'veza je prekinuta'; Code = 0 }) } }
        if (-not $vr.Ok) { $vErr = Join-NetViaErrors $vr.Errs }
        try { $s.VPs.Dispose() } catch { }
        $s.VPs = $null; $s.VH = $null
    }
    $s.Ps = $null; $s.H = $null; $s.Busy = $false; $s.Wait = @{}
    $stop = [bool]$s.Ctl.Cancel; $sec = $s.Sw.Elapsed.TotalSeconds
    if ($s.SegNew) { $s.SegNew = $false; [void](Save-NetCfg); $sel = $s.Scope; Initialize-NetCards; $s.Scope = $sel }
    $ntFull.IsChecked = $false
    if (-not $stop -and -not $err) { Update-NetKnown }
    Update-NetView
    if (-not $err -and $null -ne $res -and -not $res.Ok) { $err = [string]$res.Error }
    if ($err) { Set-Msg $ntStatus "Skeniranje nije uspjelo: $err" 'err'; Write-AuditLog "MREZA    skeniranje nije uspjelo: $err"; return }
    if ($stop) { Set-Msg $ntStatus 'Skeniranje je prekinuto - prikazano je ono što je nađeno do tada.' 'muted' -NoToast; return }
    if ($null -ne $vErr) {
        Set-Msg $ntStatus "$($vErr.Text)$(if ($vErr.Cmd) { "  $($vErr.Cmd)" })  Ostale lokacije nisu skenirane (Mreže... - Provjeri vezu)." 'err'
        $ntStatus.ToolTip = $vErr.Raw
        Write-AuditLog "MREZA    skeniranje preko servera nije uspjelo: $($vErr.Raw)"
        return
    }
    $pc = @($s.Table.Rows | Where-Object { [string]$_['Vrsta'] -eq 'Računar' })
    $no = @($pc | Where-Object { -not [string]$_['Naziv'] }).Count
    $t = "Skenirano u $((Get-Date).ToString('HH:mm')) za $(Format-NetTime $sec)."
    if ($no) { $t += " Bez naziva: $(Get-NetWord $no 'računar' 'računara' 'računara')." }
    $src = @(foreach ($k in @('AD', 'Pantheon')) { if ($s.Info.ContainsKey($k) -and -not $s.Info[$k].Ok) { $(if ($k -eq 'AD') { 'Active Directory' } else { 'baza Pantheona' }) } })
    if ($src.Count) { $t += " Nije dostupno: $($src -join ', ') - nazivi su samo iz ostalih izvora." }
    Set-Msg $ntStatus $t 'muted' -NoToast
    $ntStatus.ToolTip = $(if ($src.Count) { (@(foreach ($k in @($s.Info.Keys)) { if (-not $s.Info[$k].Ok) { "${k}: $($s.Info[$k].Text)" } }) -join "`n") } else { $null })
    Write-AuditLog "MREZA    skenirano: $($s.Times.Count) lokacija, $($pc.Count) racunara, $(@($s.Table.Select("Vrsta = 'Uređaj'")).Count) uredjaja, $([int]$sec) s"
}

# ---------- ugaseni (4.20.0): racunari koji su ranije bili upaljeni, a na zadnjem skeniranju se nisu javili ----------
# Pamte se (naziv, zadnja adresa, MAC, sistem, kad su zadnji put vidjeni) u mreza-racunari.json u folderu podataka Cer IT-a; 180 dana.
function Get-NetKnownFile { return (Join-Path (Get-CerDataDir) 'mreza-racunari.json') }
function Import-NetKnown {
    $h = @{}
    try {
        $f = Get-NetKnownFile
        if (Test-Path -LiteralPath $f) {
            foreach ($x in @([IO.File]::ReadAllText($f, [Text.Encoding]::UTF8) | ConvertFrom-Json)) {
                if (-not $x.Name -or (ConvertFrom-NetIp ([string]$x.Ip)) -lt 0) { continue }
                $seen = [datetime]$x.Seen
                if ($seen -lt (Get-Date).AddDays(-180)) { continue }
                $h[[string]$x.Name] = @{ Name = [string]$x.Name; Ip = [string]$x.Ip; Mac = [string]$x.Mac; Os = [string]$x.Os; Desc = [string]$x.Desc; Seen = $seen }
            }
        }
    } catch { Write-AuditLog "MREZA    spisak racunara nije procitan: $($_.Exception.Message)" }
    return $h
}
function Save-NetKnown {
    $s = $state.Net
    foreach ($ip in @($s.Hosts.Keys)) {
        $r = $s.Hosts[$ip].Row
        $n = [string]$r['Naziv']
        if ([string]$r['Vrsta'] -ne 'Računar' -or -not $n -or [string]$r['Izvor'] -eq 'ranije' -or [int]$r['Scan'] -ne $s.ScanId) { continue }
        $o = $s.Known[$n]
        $s.Known[$n] = @{ Name = $n; Ip = $ip; Mac = $(if ([string]$r['MAC']) { [string]$r['MAC'] } elseif ($null -ne $o) { $o.Mac } else { '' })
                          Os = $(if ([string]$r['Sistem']) { [string]$r['Sistem'] } elseif ($null -ne $o) { $o.Os } else { '' }); Desc = [string]$r['Opis']; Seen = (Get-Date) }
        if (-not [string]$r['MAC'] -and $s.Known[$n].Mac) { $r['MAC'] = $s.Known[$n].Mac }
    }
    try {
        $f = Get-NetKnownFile; $dir = Split-Path -Parent $f
        if (-not (Test-Path -LiteralPath $dir)) { [void](New-Item -ItemType Directory -Path $dir -Force) }
        $a = @($s.Known.Values | Sort-Object { $_.Name } | ForEach-Object { [pscustomobject]@{ Name = $_.Name; Ip = $_.Ip; Mac = $_.Mac; Os = $_.Os; Desc = $_.Desc; Seen = $_.Seen.ToString('s') } })
        [IO.File]::WriteAllText($f, (ConvertTo-Json -InputObject $a -Depth 3), (New-Object Text.UTF8Encoding($false)))
    } catch { Write-AuditLog "MREZA    spisak racunara nije sacuvan: $($_.Exception.Message)" }
}
function Update-NetKnown { Save-NetKnown; Update-NetOff }
function Update-NetOff {                                                     # redovi Ugasen: samo lokacije koje su skenirane
    $s = $state.Net
    foreach ($r in @($s.OffRows)) { try { $s.Table.Rows.Remove($r) } catch { } }
    $s.OffRows = @()
    $on = @{}; $mac = @{}
    foreach ($h in $s.Hosts.Values) { if ([string]$h.Row['Naziv'] -and [string]$h.Row['Izvor'] -ne 'ranije') { $on[[string]$h.Row['Naziv']] = $true }; if ([string]$h.Row['MAC']) { $mac[[string]$h.Row['MAC']] = $true } }
    $new = New-Object System.Collections.ArrayList
    foreach ($k in $s.Known.Values) {
        if ($on.ContainsKey($k.Name) -or ($k.Mac -and $mac.ContainsKey($k.Mac))) { continue }
        $n = ConvertFrom-NetIp $k.Ip; $net = $null
        foreach ($x in $s.Nets) { if ($n -ge $x.From -and $n -le $x.To) { $net = $x; break } }
        if ($null -eq $net -or -not $s.Times.ContainsKey($net.Id)) { continue }
        $r = $s.Table.NewRow()
        $r['Lokacija'] = $net.Name; $r['Net'] = $net.Id; $r['IP'] = $k.Ip; $r['IpN'] = $n; $r['Naziv'] = $k.Name; $r['Vrsta'] = 'Ugašen'; $r['Stanje'] = 'ne'; $r['Scan'] = 0
        $r['Korisnik'] = ''; $r['Izvor'] = ''; $r['Nadjen'] = ''; $r['MAC'] = $k.Mac; $r['Sistem'] = $k.Os; $r['Opis'] = $k.Desc; $r['Vrijeme'] = $k.Seen.ToString('dd.MM.yyyy. HH:mm')
        $r['Boja'] = $NetKinds['Ugašen']; $r['BojaBg'] = Get-CerTint $r['Boja']
        $r['_Trazi'] = ConvertTo-CerSearch "$($net.Name) $($k.Ip) $($k.Name) $($k.Os) $($k.Desc) $($k.Mac)"
        [void]$s.Table.Rows.Add($r); [void]$new.Add($r)
    }
    $s.OffRows = $new.ToArray()
}
function Remove-NetKnown($rows) {
    foreach ($r in @($rows | Where-Object { [string]$_['Vrsta'] -eq 'Ugašen' })) { [void]$state.Net.Known.Remove([string]$r['Naziv']) }
    Update-NetKnown; Update-NetView
}

# ---------- spisak mreza (lokacija = opseg), po jedna u redu; moze se zalijepiti iz Excela ----------
function Show-NetEdit {
    $s = $state.Net
    if ($s.Busy) { return }
    $w = New-WpfWindow $mrezaSpisakXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $ntWin)
    $d = @{ Win = $w; Ok = $false }
    foreach ($n in @('NlText', 'NlInfo', 'NlSave', 'NlVia', 'NlViaBox', 'NlSrv', 'NlUser', 'NlPwd', 'NlPwdL', 'NlTest', 'NlViaMsg', 'NlCmd', 'NlSrv2', 'NlUser2', 'NlPwd2', 'NlPwdL2', 'NlUserR', 'NlPwdR', 'NlPwdLR')) { $d[$n] = $w.FindName($n) }
    $state.NetDlg = $d
    $wid = 0; foreach ($n in $s.Nets) { $wid = [Math]::Max($wid, $n.Name.Length) }
    $d.NlText.Text = (@($s.Nets | ForEach-Object { "$($_.Name.PadRight($wid)) = $($_.Cidr)" }) -join "`r`n")
    $v = $s.Via
    $d.NlVia.IsChecked = [bool]$v.On; $d.NlSrv.Text = $v.Server; $d.NlUser.Text = $v.User; $d.NlSrv2.Text = $v.Server2; $d.NlUser2.Text = $v.User2
    if ($v.Pass2) { $d.NlPwdL2.Text = 'Lozinka (sačuvana)' }
    $d.NlUserR.Text = $v.UserR; if ($v.PassR) { $d.NlPwdLR.Text = 'Lozinka (sačuvana)' }
    if ($v.Pass) { $d.NlPwdL.Text = 'Lozinka (sačuvana)' }
    $d.NlVia.Add_Click({ Update-NetEdit })
    foreach ($tb in @($d.NlSrv, $d.NlUser, $d.NlSrv2, $d.NlUser2, $d.NlUserR)) { $tb.Add_TextChanged({ Update-NetEdit }) }
    $d.NlPwd.Add_PasswordChanged({ Update-NetEdit }); $d.NlPwd2.Add_PasswordChanged({ Update-NetEdit }); $d.NlPwdR.Add_PasswordChanged({ Update-NetEdit })
    $d.NlTest.Add_Click({ Start-NetViaTest })
    $d.Timer = New-Object System.Windows.Threading.DispatcherTimer; $d.Timer.Interval = [TimeSpan]::FromMilliseconds(150)
    $d.Timer.Add_Tick({ Update-NetViaTest })
    $w.Add_Closed({ $x = $state.NetDlg; if ($null -ne $x) { $x.Timer.Stop(); if ($null -ne $x.Ps) { Add-CerOrphan $x.Ps $x.H; $x.Ps = $null } } })
    $d.NlText.Add_TextChanged({ Update-NetEdit })
    $d.NlSave.Add_Click({ $x = $state.NetDlg; if ($x.NlSave.IsEnabled) { $x.Ok = $true; $x.Win.Close() } })
    Update-NetEdit
    $w.Add_ContentRendered({ $x = $state.NetDlg; if ($null -ne $x) { [void]$x.NlText.Focus(); $x.NlText.CaretIndex = $x.NlText.Text.Length } })
    try { [void]$w.ShowDialog() } finally { $state.NetDlg = $null }
    if ($d.Ok) {
        $s.Via = $d.Via
        $okV = Save-NetVia $s.Via
        Set-NetList $d.Parsed.Items
        if (-not $okV) { Set-Msg $ntStatus 'Server za skeniranje nije sačuvan u config.ini (fajl je zaštićen od upisa?).' 'err' }
    }
}
# unos servera iz prozora; prazna lozinka = ostaje sacuvana (samo za isti server i nalog)
function Get-NetViaInput {
    $d = $state.NetDlg; $v = $state.Net.Via
    $n = @{ On = ($d.NlVia.IsChecked -eq $true); Msg = '' }
    foreach ($k in '', '2') {
        $n["Server$k"] = $d["NlSrv$k"].Text.Trim(); $n["User$k"] = $d["NlUser$k"].Text.Trim(); $n["Pass$k"] = [string]$d["NlPwd$k"].Password
        if (-not $n["Pass$k"] -and $n["Server$k"] -eq $v["Server$k"] -and $n["User$k"] -eq $v["User$k"]) { $n["Pass$k"] = [string]$v["Pass$k"] }
    }
    $n.UserR = $d.NlUserR.Text.Trim(); $n.PassR = [string]$d.NlPwdR.Password
    if (-not $n.PassR -and $n.UserR -eq $v.UserR) { $n.PassR = [string]$v.PassR }
    if (-not $n.UserR) { $n.PassR = '' }
    if ($n.Server -notmatch '^[\w.-]+$') { $n.Msg = 'Upiši naziv ili IP adresu servera.' }
    elseif (-not $n.User) { $n.Msg = 'Upiši nalog na serveru (DOMEN\korisnik).' }
    elseif (-not $n.Pass) { $n.Msg = 'Upiši lozinku.' }
    elseif ($n.Server2 -and $n.Server2 -notmatch '^[\w.-]+$') { $n.Msg = 'Rezervni server: upiši naziv ili IP adresu.' }
    elseif ($n.Server2 -and $n.User2 -and -not $n.Pass2) { $n.Msg = 'Rezervni server: upiši lozinku za taj nalog.' }
    elseif ($n.UserR -and -not $n.PassR) { $n.Msg = 'Nalog za radnje: upiši lozinku.' }
    if (-not $n.Server2) { $n.User2 = ''; $n.Pass2 = '' } elseif (-not $n.User2) { $n.Pass2 = '' }
    return $n
}
function Start-NetViaTest {
    $d = $state.NetDlg; $n = Get-NetViaInput
    if ($null -ne $d.Ps -or $n.Msg) { return }
    $srvs = @(Get-NetSrvs $n)
    $d.Ps = [PowerShell]::Create()
    [void]$d.Ps.AddScript({
        param($srvs)
        foreach ($s in $srvs) {
            try {
                $cred = New-Object System.Management.Automation.PSCredential($s.User, (ConvertTo-SecureString $s.Pass -AsPlainText -Force))
                $r = Invoke-Command -ComputerName $s.Srv -Credential $cred -SessionOption (New-PSSessionOption -OpenTimeout 15000 -NoMachineProfile) -ScriptBlock { $env:COMPUTERNAME } -ErrorAction Stop
                @{ Ok = $true; Srv = $s.Srv; Name = [string]$r; Error = ''; Code = 0 }
            } catch { $c = 0; try { if ($null -ne $_.Exception.ErrorCode) { $c = [int]$_.Exception.ErrorCode } } catch { }; @{ Ok = $false; Srv = $s.Srv; Name = ''; Error = [string]$_.Exception.Message; Code = $c } }
        }
    }.ToString()).AddArgument([object[]]$srvs)
    $d.H = $d.Ps.BeginInvoke(); $d.NlTest.IsEnabled = $false
    Show-NetViaMsg "Povezujem se: $(@($srvs | ForEach-Object { $_.Srv }) -join ', ')..." 'MutedBrush' ''
    $d.Timer.Start()
}
function Show-NetViaMsg([string]$text, [string]$brush, [string]$cmd) {
    $d = $state.NetDlg
    $d.NlViaMsg.Text = $text; $d.NlViaMsg.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $brush)
    $d.NlCmd.Text = $cmd; Show-Visible $d.NlViaMsg ([bool]$text); Show-Visible $d.NlCmd ([bool]$cmd)
}
function Update-NetViaTest {
    $d = $state.NetDlg
    if ($null -eq $d -or $null -eq $d.Ps -or -not $d.H.IsCompleted) { return }
    $d.Timer.Stop(); $rs = @()
    try { $rs = @($d.Ps.EndInvoke($d.H)) } catch { $rs = @(@{ Ok = $false; Srv = ''; Error = $_.Exception.Message; Code = 0 }) }
    try { $d.Ps.Dispose() } catch { }
    $d.Ps = $null; $d.NlTest.IsEnabled = $true
    $good = @($rs | Where-Object { $_.Ok } | ForEach-Object { "$($_.Srv) ($($_.Name))" }); $bad = @($rs | Where-Object { -not $_.Ok })
    $t = $(if ($good.Count) { "Veza radi: $($good -join ', ').  " } else { '' })
    if ($bad.Count -eq 0) { Show-NetViaMsg $t.Trim() 'OkBrush' ''; return }
    $e = Join-NetViaErrors $bad
    Show-NetViaMsg ($t + $(if ($good.Count -and $bad.Count -eq 1) { "$($bad[0].Srv): " }) + $e.Text) $(if ($good.Count) { 'WarnBrush' } else { 'ErrBrush' }) $e.Cmd
}
function Update-NetEdit {
    $d = $state.NetDlg
    if ($null -eq $d) { return }
    $p = ConvertFrom-NetText $d.NlText.Text
    $d.Parsed = $p
    $sum = [long]0; foreach ($i in $p.Items) { $sum += $i.Count }
    if ($p.Errors.Count) { $t = (@($p.Errors | Select-Object -First 4) -join "`n") + $(if ($p.Errors.Count -gt 4) { "`n... i još $($p.Errors.Count - 4)" }); $k = 'ErrBrush' }
    elseif ($p.Items.Count -eq 0) { $t = 'Spisak je prazan.'; $k = 'MutedBrush' }
    else {
        $t = "$(Get-NetWord $p.Items.Count 'mreža' 'mreže' 'mreža'), ukupno $($sum.ToString('#,0', [Globalization.CultureInfo]::GetCultureInfo('de-DE'))) adresa."; $k = 'OkBrush'
        $big = @($p.Items | Where-Object { $_.Big })
        if ($big.Count) { $t += "`n$(@($big | ForEach-Object { $_.Name }) -join ', '): veliki opseg - prvo skeniranje traje nekoliko minuta, sljedeća samo segmente koji se koriste." }
        if ($p.Warn.Count) { $t += "`n" + (@($p.Warn | Select-Object -First 3) -join "`n"); $k = 'WarnBrush' }
    }
    $d.NlInfo.Text = $t
    $d.NlInfo.SetResourceReference([System.Windows.Controls.TextBlock]::ForegroundProperty, $k)
    $v = Get-NetViaInput; $d.Via = $v
    Show-Visible $d.NlViaBox $v.On
    $d.NlTest.IsEnabled = (-not $v.Msg -and $null -eq $d.Ps)
    if ($v.On -and $null -eq $d.Ps) { Show-NetViaMsg $v.Msg 'MutedBrush' '' }
    $d.NlSave.IsEnabled = ($p.Errors.Count -eq 0 -and (-not $v.On -or -not $v.Msg))
}
function Set-NetList($items) {
    $s = $state.Net
    foreach ($i in $items) { foreach ($o in $s.Nets) { if ($o.Cidr -eq $i.Cidr) { $i.Segs = @($o.Segs) } } }
    $s.Nets = @($items); Initialize-NetState
    if (Save-NetCfg) { Set-Msg $ntStatus "Sačuvano: $(Get-NetWord $s.Nets.Count 'mreža' 'mreže' 'mreža')." 'ok' } else { Set-Msg $ntStatus 'Spisak mreža nije sačuvan u config.ini (fajl je zaštićen od upisa?) - važi do zatvaranja aplikacije.' 'err' }
}
# nov spisak mreza: prazna tabela i kartice
function Initialize-NetState {
    $s = $state.Net
    for ($i = 0; $i -lt $s.Nets.Count; $i++) { $s.Nets[$i].Id = $i }
    $s.Hosts = @{}; $s.Names = @{}; $s.Times = @{}; $s.Wait = @{}; $s.Scope = -1
    $s.Table = New-NetTable; $s.OffRows = @()
    $dv = $s.Table.DefaultView; $dv.Sort = 'Net ASC, IpN ASC'
    $ntGrid.ItemsSource = $dv
    Initialize-NetCards
    Update-NetView
}

# ---------- prozor ----------
$ntWin = New-WpfWindow $mrezaXaml
Add-Chrome $ntWin
$ntBtnTheme = $ntWin.FindName('BtnThemeNt'); $ntBtnTheme.Add_Click({ Switch-AppTheme })
$ntGrid = $ntWin.FindName('GridNt'); $ntStatus = $ntWin.FindName('StatusNt'); $ntCount = $ntWin.FindName('CountNt'); $ntSearch = $ntWin.FindName('TxtSearchNt')
$ntCards = $ntWin.FindName('CardsNt'); $ntCardsBox = $ntWin.FindName('CardsBoxNt'); $ntGridBox = $ntWin.FindName('GridBoxNt'); $ntEmpty = $ntWin.FindName('EmptyNt')
$ntScan = $ntWin.FindName('BtnScanNt'); $ntScanText = $ntWin.FindName('ScanTextNt'); $ntStop = $ntWin.FindName('BtnStopNt'); $ntEdit = $ntWin.FindName('BtnNetsNt'); $ntExport = $ntWin.FindName('BtnExportNt')
$ntPc = $ntWin.FindName('RbPcNt'); $ntAll = $ntWin.FindName('RbAllNt'); $ntOff = $ntWin.FindName('RbOffNt'); $ntFull = $ntWin.FindName('ChkFullNt'); $ntAuto = $ntWin.FindName('CmbAutoNt')
$ntProgBox = $ntWin.FindName('ProgBoxNt'); $ntProg = $ntWin.FindName('ProgNt'); $ntProgText = $ntWin.FindName('ProgTextNt')
$NetAuto = @(@(0, 'Isključeno'), @(5, 'Svakih 5 min'), @(15, 'Svakih 15 min'), @(30, 'Svakih 30 min'))
foreach ($x in $NetAuto) { [void]$ntAuto.Items.Add($x[1]) }
$ntAuto.SelectedIndex = 0
foreach ($c in @(@('Lokacija', 'Lokacija', 1.3), @('IP', 'IP adresa', 0.9), @('Naziv', 'Naziv računara', 1.3))) { [void]$ntGrid.Columns.Add((New-CerColumn $ntWin $c[0] $c[1] $c[2])) }
$ntGrid.Columns[1].SortMemberPath = 'IpN'
[void]$ntGrid.Columns.Add((New-CerBadgeColumn $ntWin 'Vrsta' 'Vrsta' 'Boja' 'BojaBg' 0.8))
foreach ($c in @(@('Korisnik', 'U Pantheonu', 1.2), @('Sistem', 'Sistem', 1.1), @('Opis', 'Opis (AD)', 1.2), @('MAC', 'MAC adresa', 1.2))) { [void]$ntGrid.Columns.Add((New-CerColumn $ntWin $c[0] $c[1] $c[2])) }
foreach ($c in @(@('Odziv', 'Ping (ms)', 0.8), @('Izvor', 'Naziv iz', 0.7), @('Nadjen', 'Nađen preko', 0.7))) { [void]$ntGrid.Columns.Add((New-CerColumn $ntWin $c[0] $c[1] $c[2] $false 'Center')) }
$ntColSeen = New-CerColumn $ntWin 'Vrijeme' 'Viđen' 1.25
[void]$ntGrid.Columns.Add($ntColSeen)
$state.NetCols = Enable-CerColumnChooser $ntWin $ntGrid 'Mreza' $null $null @('Opis', 'Nadjen', 'Vrijeme')
$state.Net = @{ Nets = @(Import-NetCfg); Busy = $false; Scope = -1; ScanId = 0; Ad = @{}; Info = @{}; Active = @{}; Via = (Import-NetVia); VPs = $null; VH = $null; VCtl = $null; Known = (Import-NetKnown); OffRows = @(); SegNew = $false; Cards = @{}; Table = (New-NetTable); Wait = @{}; Times = @{}; Hosts = @{}; Names = @{}; Ctl = $null; Seen = $false }
$state.Net.Timer = New-Object System.Windows.Threading.DispatcherTimer
$state.Net.Timer.Interval = [TimeSpan]::FromMilliseconds(200)
$state.Net.Timer.Add_Tick({ Update-NetPoll })
$state.Net.AutoTimer = New-Object System.Windows.Threading.DispatcherTimer
$state.Net.AutoTimer.Add_Tick({ if ($ntWin.IsVisible -and $state.LoggedIn) { Start-NetScan -Quiet } })
$ntAuto.Add_SelectionChanged({
    $t = $state.Net.AutoTimer; $t.Stop()
    $m = [int]$NetAuto[[Math]::Max(0, $ntAuto.SelectedIndex)][0]
    if ($m -gt 0) { $t.Interval = [TimeSpan]::FromMinutes($m); $t.Start() }
})
Initialize-NetState
Add-OClearButton $ntSearch $ntWin
$ntSearch.Add_TextChanged({ Update-NetView })
$ntPc.Add_Checked({ Update-NetView }); $ntAll.Add_Checked({ Update-NetView })
$ntOff.Add_Checked({ $ntColSeen.Visibility = 'Visible'; Update-NetView })                       # ugaseni: kad je zadnji put vidjen
$ntScan.Add_Click({ Start-NetScan })
$ntStop.Add_Click({ Stop-NetScan })
$ntEdit.Add_Click({ Show-NetEdit })
$ntWin.FindName('BtnAddNt').Add_Click({ Show-NetEdit })
Set-CerExportButton $ntWin $ntExport { Invoke-ExportGrid $ntGrid 'Računari na mreži' $ntStatus $ntWin $null } { Export-GridPdf $ntGrid 'Računari na mreži' $ntStatus $ntWin }
$ntWin.Add_PreviewKeyDown({
    param($s, $e)
    $ctrl = ([System.Windows.Input.Keyboard]::Modifiers -band [System.Windows.Input.ModifierKeys]::Control)
    if ($e.Key -eq 'F5') { $e.Handled = $true; Start-NetScan; return }
    if ($ctrl -and $e.Key -eq 'F') { $e.Handled = $true; [void]$ntSearch.Focus(); $ntSearch.SelectAll(); return }
    if ($ctrl -and $e.Key -eq 'E') { $e.Handled = $true; Invoke-ExportGrid $ntGrid 'Računari na mreži' $ntStatus $ntWin $null; return }
    if ($e.Key -eq 'Escape') {
        if ($ntSearch.IsKeyboardFocusWithin -and $ntSearch.Text) { $e.Handled = $true; $ntSearch.Text = '' } elseif ($state.Net.Busy) { $e.Handled = $true; Stop-NetScan }
    }
})
# prelazak na drugu stranicu ne prekida skeniranje (rezultat ceka); odjava i izlaz ga prekidaju
$ntWin.Add_Closing({
    param($sender, $e)
    if ($state.AppClosing) { Stop-NetScan; return }
    $e.Cancel = $true
    $sender.Hide()
    Show-Home
})
$mBtnNet.Add_Click({
    if (-not $Perm.Sesije) { return }
    Show-ToolWindow $ntWin
    Update-NetView
    $s = $state.Net
    if (-not $s.Seen -and $s.Nets.Count -and $ntWin.IsVisible) {             # prvo otvaranje: odmah skenira (veliki opseg koji jos nije skeniran - tek na dugme)
        $s.Seen = $true
        if (-not @($s.Nets | Where-Object { $_.Big -and -not $_.Segs.Count }).Count) { Start-NetScan }
        else { Set-Msg $ntStatus 'Klikni Skeniraj sve. Prvo skeniranje velikog opsega traje nekoliko minuta (radi u pozadini), a sljedeća su brza.' 'muted' -NoToast }
    }
})
