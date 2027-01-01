# =====================================================================
#  RACUNARI NA MREZI - RADNJE (4.20.0), desni klik: udaljena radna povrsina, podaci, poruka, restart, gasenje, otkazivanje, paljenje.
#  * Samo administrator (licenca kao za SSMS). Na racunarima se koristi Nalog za radnje iz Mreze... (4.20.1; prazan = nalog servera): mreze do kojih ovaj racunar
#    ne moze direktno idu preko servera (Invoke-Command), a ostale sa ovog racunara.
#  * Prije gasenja se provjeri naziv racunara na toj adresi: ako je adresu u medjuvremenu dobio drugi racunar, ne radi se nista.
#  * Zasticeno: ovaj racunar, server baze i serveri za skeniranje se ne mogu ugasiti odavde; ostali serveri samo jedan po jedan, uz upisan naziv.
#  * Gasenje: InitiateSystemShutdownEx (SMB / RPC; resursi\CerNetOps.cs), pa WMI (DCOM, WinRM). Poruka i podaci: WMI.
#  * Paljenje: Wake-on-LAN. Ruteri obicno ne propustaju broadcast, pa ga po izboru posalje i upaljen racunar sa iste lokacije.
#  * Svaka radnja ide u audit log (racunari i ishod); lozinka nikad.
# =====================================================================
$mrezaRadnjaXaml = Get-CerText 'xaml\mrezaRadnja.xaml'
$NetOpsCs = Get-CerText 'resursi\CerNetOps.cs'
$NetOpDefs = @{
    off     = @{ T = 'Ugasi';                     Run = 'Ugasi';           Big = 'Gašenje';                 Danger = $true }
    restart = @{ T = 'Restartuj';                 Run = 'Restartuj';       Big = 'Restart';                 Danger = $true }
    abort   = @{ T = 'Otkaži zakazano gašenje';   Run = 'Otkaži gašenje';  Big = 'Otkazivanje gašenja' }
    msg     = @{ T = 'Pošalji poruku';            Run = 'Pošalji';         Big = 'Poruka' }
    info    = @{ T = 'Podaci o računaru';         Run = 'Pročitaj ponovo'; Big = 'Podaci' }
    wake    = @{ T = 'Upali';                     Run = 'Upali';           Big = 'Paljenje' }
}
$NetOpDelays = @(@(0, 'Odmah'), @(60, 'Za 1 minut'), @(300, 'Za 5 minuta'), @(900, 'Za 15 minuta'), @(1800, 'Za 30 minuta'), @(3600, 'Za 1 sat'))

# ---------- radi na serveru ili na ovom racunaru (Windows PowerShell 5.1 i 7); vraca po jedan @{ K = 'res'; ... } za svaki racunar ----------
$NetOpsWork = {
    param($targets, $op, $o, $cred, $cs)
    @{ K = 'link' }
    $one = {
        param($t, $op, $o, $cred, $cs)
        $ErrorActionPreference = 'Stop'
        $r = @{ K = 'res'; Ip = [string]$t.Ip; Ok = $false; Text = ''; Name = ''; Mac = ''; Os = ''; Auth = $false }
        $want = [string]$t.Name
        if ($cred.UserName.StartsWith('.\')) {                                # .\nalog = lokalni nalog na samom racunaru
            $cred = New-Object System.Management.Automation.PSCredential(($(if ($want) { $want } else { [string]$t.Ip }) + $cred.UserName.Substring(1)), $cred.Password)
        }
        $same = { param([string]$a, [string]$b) if (-not $b) { return $true }; $a.Substring(0, [Math]::Min(15, $a.Length)) -ieq $b.Substring(0, [Math]::Min(15, $b.Length)) }
        $port = {
            param([int]$p)
            $c = New-Object System.Net.Sockets.TcpClient
            try { $a = $c.BeginConnect([string]$t.Ip, $p, $null, $null); ($a.AsyncWaitHandle.WaitOne(1500) -and $c.Connected) } catch { $false } finally { $c.Close() }
        }
        $s = $null
        try {
            $smb = & $port 445; $rpc = & $port 135; $wsm = & $port 5985
            if (-not ($smb -or $rpc -or $wsm)) { $r.Text = 'Ne dozvoljava upravljanje: ugašen je ili njegov firewall blokira portove 445, 135 i 5985.'; return $r }
            $code = 0
            if ($smb -and @('off', 'restart', 'abort') -contains $op) {
                if (-not ('CerNetOps' -as [type])) { try { Add-Type -TypeDefinition $cs } catch { if (-not ('CerNetOps' -as [type])) { $code = -1 } } }
                if ($code -eq 0) {
                    $nc = $cred.GetNetworkCredential(); $nm = ''
                    $code = [CerNetOps]::Run($op, [string]$t.Ip, $nc.UserName, $nc.Domain, $nc.Password, $want, [string]$o.Msg, [int]$o.Secs, [bool]$o.Force, [ref]$nm)
                    $r.Name = $nm
                    if ($code -eq 0) { $r.Ok = $true; $r.Text = [string]$o.Done; return $r }
                    if ($code -eq -2) { $r.Text = "Nije urađeno: na ovoj adresi je sada računar $nm, a ne $want. Skeniraj ponovo."; return $r }
                    if ($code -eq 1326) { $r.Auth = $true; $r.Text = 'Nalog ili lozinka nisu tačni.'; return $r }
                    if ($code -eq 1190) { $r.Text = 'Gašenje je već zakazano (prvo ga otkaži).'; return $r }
                    if ($code -eq 1115) { $r.Text = 'Računar se već gasi.'; return $r }
                    if ($code -eq 1116) { $r.Ok = $true; $r.Text = 'Nije bilo zakazanog gašenja.'; return $r }
                }
            }
            $last = ''
            foreach ($p in @($(if ($rpc) { 'Dcom' }), $(if ($wsm) { 'Wsman' }))) {
                if (-not $p) { continue }
                try {
                    $s = New-CimSession -ComputerName $(if ($p -eq 'Wsman' -and $want) { $want } else { [string]$t.Ip }) -Credential $cred -SessionOption (New-CimSessionOption -Protocol $p) -OperationTimeoutSec 20
                    $pc = Get-CimInstance -CimSession $s -ClassName Win32_ComputerSystem
                    break
                } catch { $last = [string]$_.Exception.Message; if ($null -ne $s) { try { Remove-CimSession $s } catch { } }; $s = $null }
            }
            if ($null -eq $s) {
                if ($code -eq 5 -or $last -match 'Access is denied|0x80070005|E_ACCESSDENIED') { $r.Text = "Nalog $($cred.UserName) nema administratorska prava na ovom računaru (ili lozinka nije tačna). Mijenja se u: Mreže... - Nalog za radnje." }
                elseif ($last) { $r.Text = 'Veza nije uspjela: ' + ($last -replace '\s+', ' ').Trim() }
                else { $r.Text = "Veza nije uspjela (greška $code)." }
                return $r
            }
            $r.Name = [string]$pc.Name
            if (-not (& $same $r.Name $want)) { $r.Text = "Nije urađeno: na ovoj adresi je sada računar $($r.Name), a ne $want. Skeniraj ponovo."; return $r }
            $exec = { param([string]$cmd) [int](Invoke-CimMethod -CimSession $s -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = $cmd }).ReturnValue }
            if ($op -eq 'off' -or $op -eq 'restart') {
                $fl = $(if ($op -eq 'restart') { 2 } else { 8 }); if ($o.Force) { $fl += 4 }
                $os = Get-CimInstance -CimSession $s -ClassName Win32_OperatingSystem
                $rc = [int](Invoke-CimMethod -InputObject $os -CimSession $s -MethodName Win32ShutdownTracker -Arguments @{ Timeout = [uint32]$o.Secs; Comment = [string]$o.Msg; ReasonCode = [uint32]0; Flags = [int]$fl }).ReturnValue
                if ($rc -eq 0) { $r.Ok = $true; $r.Text = [string]$o.Done } elseif ($rc -eq 1190) { $r.Text = 'Gašenje je već zakazano (prvo ga otkaži).' } else { $r.Text = "Windows je odbio gašenje (greška $rc)." }
            }
            elseif ($op -eq 'abort') { $rc = & $exec 'shutdown.exe /a'; $r.Ok = ($rc -eq 0); $r.Text = $(if ($rc -eq 0) { 'Otkazano (ako je bilo zakazano).' } else { "Nije uspjelo (greška $rc)." }) }
            elseif ($op -eq 'msg') { $rc = & $exec ('msg.exe * /TIME:3600 ' + [string]$o.Msg); $r.Ok = ($rc -eq 0); $r.Text = $(if ($rc -eq 0) { 'Poslato.' } else { "Poruka nije poslata (greška $rc; Windows Home nema ovu mogućnost)." }) }
            else {
                $q = { param([string]$cl, [string]$f) try { @(if ($f) { Get-CimInstance -CimSession $s -ClassName $cl -Filter $f } else { Get-CimInstance -CimSession $s -ClassName $cl }) } catch { @() } }
                $os = @(& $q 'Win32_OperatingSystem' '')[0]; $cpu = @(& $q 'Win32_Processor' '')[0]; $bios = @(& $q 'Win32_BIOS' '')[0]
                $l = New-Object System.Collections.ArrayList
                $r.Os = ([string]$os.Caption -replace '^Microsoft\s+', '').Trim()
                [void]$l.Add("Prijavljen: $(if ($pc.UserName) { $pc.UserName } else { 'niko (ili preko udaljene radne površine)' })")
                if ($null -ne $os.LastBootUpTime) { $up = $os.LocalDateTime - $os.LastBootUpTime; [void]$l.Add("Upaljen od $($os.LastBootUpTime.ToString('dd.MM.yyyy. HH:mm')) ($([int][Math]::Floor($up.TotalDays)) d $($up.Hours) h)") }
                [void]$l.Add("$($r.Os) $($os.Version)")
                [void]$l.Add(("$($pc.Manufacturer) $($pc.Model)" -replace '\s+', ' ').Trim() + $(if ($bios.SerialNumber) { ", serijski $($bios.SerialNumber)" }))
                [void]$l.Add("$(([string]$cpu.Name -replace '\s+', ' ').Trim()), RAM $([Math]::Round($pc.TotalPhysicalMemory / 1GB)) GB (slobodno $([Math]::Round($os.FreePhysicalMemory / 1MB, 1)) GB)")
                foreach ($d in (& $q 'Win32_LogicalDisk' 'DriveType = 3')) { if ($d.Size) { [void]$l.Add("Disk $($d.DeviceID) slobodno $([Math]::Round($d.FreeSpace / 1GB)) od $([Math]::Round($d.Size / 1GB)) GB$(if ($d.FreeSpace / $d.Size -lt 0.1) { ' - PRI KRAJU' })") } }
                foreach ($n in (& $q 'Win32_NetworkAdapterConfiguration' 'IPEnabled = TRUE')) { if (@($n.IPAddress) -contains [string]$t.Ip) { $r.Mac = ([string]$n.MACAddress).Replace(':', '-') } }
                $r.Ok = $true; $r.Text = $l -join "`n"
            }
            return $r
        } catch { $r.Ok = $false; $r.Text = 'Greška: ' + ([string]$_.Exception.Message -replace '\s+', ' ').Trim(); return $r }
        finally { if ($null -ne $s) { try { Remove-CimSession $s } catch { } } }
    }
    if ($op -eq 'wake') {
        $relays = @{}
        foreach ($t in @($targets)) {
            $r = @{ K = 'res'; Ip = [string]$t.Ip; Ok = $false; Text = ''; Name = ''; Mac = ''; Os = ''; Auth = $false }
            try {
                if ([string]$t.Mac -notmatch '^([0-9A-Fa-f]{2}-){5}[0-9A-Fa-f]{2}$') { throw 'nije poznata MAC adresa' }
                $b = [byte[]]@(([string]$t.Mac).Split('-') | ForEach-Object { [Convert]::ToByte($_, 16) })
                $p = [byte[]](@(0xFF) * 6 + $b * 16)
                foreach ($nic in [System.Net.NetworkInformation.NetworkInterface]::GetAllNetworkInterfaces()) {
                    if ($nic.OperationalStatus -ne [System.Net.NetworkInformation.OperationalStatus]::Up) { continue }
                    foreach ($u in $nic.GetIPProperties().UnicastAddresses) {
                        if ($u.Address.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork) { continue }
                        try {
                            $c = New-Object System.Net.Sockets.UdpClient (New-Object System.Net.IPEndPoint ($u.Address, 0))
                            $c.EnableBroadcast = $true
                            foreach ($a in @('255.255.255.255', [string]$t.Bcast, [string]$t.Ip)) { if ($a) { try { [void]$c.Send($p, $p.Length, $a, 9) } catch { } } }
                            $c.Close()
                        } catch { }
                    }
                }
                $r.Ok = $true; $r.Text = 'Signal je poslat.'
                if ($t.RelayIp) {
                    $k = [string]$t.RelayIp
                    if (-not $relays.ContainsKey($k)) {
                        $relays[$k] = $null
                        foreach ($pr in 'Dcom', 'Wsman') {
                            try {
                                $cs1 = New-CimSession -ComputerName $(if ($pr -eq 'Wsman') { [string]$t.RelayName } else { $k }) -Credential $cred -SessionOption (New-CimSessionOption -Protocol $pr) -OperationTimeoutSec 20 -ErrorAction Stop
                                $nm = [string](Get-CimInstance -CimSession $cs1 -ClassName Win32_ComputerSystem -ErrorAction Stop).Name
                                if ($nm.Substring(0, [Math]::Min(15, $nm.Length)) -ieq ([string]$t.RelayName).Substring(0, [Math]::Min(15, ([string]$t.RelayName).Length))) { $relays[$k] = $cs1; break }
                                Remove-CimSession $cs1; break
                            } catch { }
                        }
                    }
                    $rc = -1
                    if ($null -ne $relays[$k]) {
                        $hex = ($b | ForEach-Object { '0x{0:X2}' -f $_ }) -join ','
                        $cmd = 'powershell.exe -NoProfile -NonInteractive -WindowStyle Hidden -Command "$p=[byte[]](@(255)*6+@(' + $hex + ')*16);$u=New-Object Net.Sockets.UdpClient;$u.EnableBroadcast=$true;1..3|%{[void]$u.Send($p,$p.Length,''255.255.255.255'',9)}"'
                        try { $rc = [int](Invoke-CimMethod -CimSession $relays[$k] -ClassName Win32_Process -MethodName Create -Arguments @{ CommandLine = $cmd } -ErrorAction Stop).ReturnValue } catch { }
                    }
                    $r.Text = $(if ($rc -eq 0) { "Signal je poslat (i sa računara $($t.RelayName))." } else { "Signal je poslat, ali ne i sa računara $($t.RelayName) - možda neće stići do lokacije." })
                }
            } catch { $r.Ok = $false; $r.Text = 'Nije poslato: ' + $_.Exception.Message }
            $r
        }
        foreach ($x in @($relays.Values)) { if ($null -ne $x) { try { Remove-CimSession $x } catch { } } }
        return
    }
    $list = @($targets)
    # prvi racunar sam: ako lozinka nije tacna, ostali se ne pokusavaju (da se nalog ne zakljuca)
    $f = & $one $list[0] $op $o $cred $cs
    $f
    if ($list.Count -le 1) { return }
    if ($f.Auth) { foreach ($t in $list[1..($list.Count - 1)]) { @{ K = 'res'; Ip = [string]$t.Ip; Ok = $false; Text = 'Preskočeno: nalog ili lozinka nisu tačni.'; Name = ''; Mac = ''; Os = ''; Auth = $true } }; return }
    $pool = [RunspaceFactory]::CreateRunspacePool(1, 16); $pool.Open()
    $jobs = New-Object System.Collections.ArrayList
    try {
        foreach ($t in $list[1..($list.Count - 1)]) {
            $ps = [PowerShell]::Create(); $ps.RunspacePool = $pool
            [void]$ps.AddScript($one.ToString()).AddArgument($t).AddArgument($op).AddArgument($o).AddArgument($cred).AddArgument($cs)
            [void]$jobs.Add(@{ Ps = $ps; H = $ps.BeginInvoke(); Ip = [string]$t.Ip })
        }
        while ($jobs.Count) {
            foreach ($j in @($jobs)) {
                if (-not $j.H.IsCompleted) { continue }
                [void]$jobs.Remove($j)
                try { $j.Ps.EndInvoke($j.H) } catch { @{ K = 'res'; Ip = $j.Ip; Ok = $false; Text = 'Greška: ' + $_.Exception.Message; Name = ''; Mac = ''; Os = ''; Auth = $false } }
                $j.Ps.Dispose()
            }
            [Threading.Thread]::Sleep(80)
        }
    } finally { $pool.Dispose() }
}
# prazan $srvs = sa ovog racunara; inace preko prvog servera koji se javi. Kad je veza uspjela, drugi server se vise ne pokusava (radnja se ne ponavlja)
$NetOpsClient = {
    param($srvs, $user, $pass, $work, $targets, $op, $o, $cs, $q)
    $mk = { param($u, $p) New-Object System.Management.Automation.PSCredential($u, (ConvertTo-SecureString $p -AsPlainText -Force)) }
    $errs = New-Object System.Collections.ArrayList
    if (@($srvs).Count -eq 0) {
        try { & ([scriptblock]::Create($work)) $targets $op $o (& $mk $user $pass) $cs | ForEach-Object { if ($_.K -eq 'res') { $q.Enqueue($_) } } }
        catch { [void]$errs.Add(@{ Srv = ''; Error = [string]$_.Exception.Message; Code = 0 }) }
        return @{ Ok = ($errs.Count -eq 0); Errs = $errs.ToArray() }
    }
    $acc = & $mk $user $pass                                                 # nalog za racunare; za vezu sa serverom je njegov nalog
    foreach ($s in $srvs) {
        $st = @{ L = $false }
        try {
            $cred = & $mk $s.User $s.Pass
            Invoke-Command -ComputerName $s.Srv -Credential $cred -SessionOption (New-PSSessionOption -OpenTimeout 15000 -NoMachineProfile) -ScriptBlock ([scriptblock]::Create($work)) -ArgumentList $targets, $op, $o, $acc, $cs -ErrorAction Stop |
                ForEach-Object { $st.L = $true; if ($_.K -eq 'res') { $q.Enqueue($_) } }
            return @{ Ok = $true; Errs = @() }
        } catch {
            $c = 0; try { if ($null -ne $_.Exception.ErrorCode) { $c = [int]$_.Exception.ErrorCode } } catch { }
            [void]$errs.Add(@{ Srv = [string]$s.Srv; Error = [string]$_.Exception.Message; Code = $c })
            if ($st.L) { break }
        }
    }
    return @{ Ok = $false; Errs = $errs.ToArray() }
}

# ---------- koga radnja smije da dira ----------
function Get-NetDbHost {                                                     # server baze bez instance i porta
    return (([string]$sServer.Text).Trim() -replace '^(tcp|np|lpc):', '' -split '[,\\]')[0].Trim()
}
function Test-NetSameHost($row, [string]$h) {
    if (-not $h) { return $false }
    if ([string]$row['IP'] -eq $h) { return $true }
    if ($h -match '^\d+(\.\d+){3}$') { return $false }
    return ([string]$row['Naziv'] -ieq ($h -split '\.')[0])
}
function Get-NetOpBlock($row) {                                              # razlog zasto se ne smije ugasiti / restartovati, ili ''
    if ([string]$row['Naziv'] -ieq $env:COMPUTERNAME -or @(Get-NetLocalIps) -contains [long]$row['IpN']) { return 'ovaj računar' }
    if (Test-NetSameHost $row (Get-NetDbHost)) { return 'server baze' }
    foreach ($x in (Get-NetSrvs $state.Net.Via)) { if (Test-NetSameHost $row $x.Srv) { return 'server za skeniranje' } }
    return ''
}
function Test-NetIsServer($row) {                                            # Windows Server, ili isti /24 kao server baze
    if ([string]$row['Sistem'] -match 'Server' -or [string]$row['Naziv'] -match '^(SRV|SERVER)|(SRV|SERVER)\d*$') { return $true }
    $h = Get-NetDbHost
    return ($h -match '^(\d+\.\d+\.\d+)\.\d+$' -and ([string]$row['IP']).StartsWith($Matches[1] + '.'))
}
function Test-NetDirectIp([long]$n) {                                        # mreza u kojoj je i ovaj racunar
    foreach ($x in $state.Net.Nets) { if ($n -ge $x.From -and $n -le $x.To) { foreach ($l in (Get-NetLocalIps)) { if ($l -ge $x.From -and $l -le $x.To) { return $true } } } }
    return $false
}
function Get-NetSelRows { return @($ntGrid.SelectedItems | Where-Object { $_ -is [System.Data.DataRowView] } | ForEach-Object { $_.Row }) }

# ---------- prozor radnje ----------
function Show-NetOp([string]$op, $rows = $null) {
    if (-not $Perm.SSMS) { Show-Toast 'Radnje nad računarima može da pokrene samo administrator.' 'err'; return }
    $srvs = @(Get-NetSrvs $state.Net.Via)
    if ($srvs.Count -eq 0) { Show-Toast 'Prvo upiši server i nalog: Mreže... - Ostale lokacije skeniraj preko servera.' 'err'; return }
    if ($null -eq $rows) { $rows = @(Get-NetSelRows) }
    $want = $(if ($op -eq 'wake') { 'Ugašen' } else { 'Računar' })
    $rows = @($rows | Where-Object { [string]$_['Vrsta'] -eq $want })
    if ($rows.Count -eq 0) { return }
    $def = $NetOpDefs[$op]; $skip = New-Object System.Collections.ArrayList; $sure = ''
    if ($def.Danger) {
        $ok = New-Object System.Collections.ArrayList
        foreach ($r in $rows) {
            $n = $(if ([string]$r['Naziv']) { [string]$r['Naziv'] } else { [string]$r['IP'] })
            $b = Get-NetOpBlock $r
            if (-not $b -and $rows.Count -gt 1 -and (Test-NetIsServer $r)) { $b = 'server - samo pojedinačno' }
            if ($b) { [void]$skip.Add("$n ($b)") } else { [void]$ok.Add($r) }
        }
        $rows = @($ok)
        if ($rows.Count -eq 0) { Show-Toast "Ne može odavde: $($skip -join ', ')." 'err'; return }
        if ($rows.Count -eq 1 -and (Test-NetIsServer $rows[0])) { $sure = $(if ([string]$rows[0]['Naziv']) { [string]$rows[0]['Naziv'] } else { [string]$rows[0]['IP'] }) }
    }
    if ($op -eq 'wake') {
        $no = @($rows | Where-Object { -not [string]$_['MAC'] })
        foreach ($r in $no) { [void]$skip.Add("$([string]$r['Naziv']) (nije poznata MAC adresa)") }
        $rows = @($rows | Where-Object { [string]$_['MAC'] })
        if ($rows.Count -eq 0) { Show-Toast 'Ne može: MAC adresa nije poznata. Kad računar bude upaljen: desni klik - Podaci o računaru.' 'err'; return }
    }
    $w = New-WpfWindow $mrezaRadnjaXaml
    Add-Chrome $w
    $w.Owner = (Get-CerOwner $ntWin)
    $d = @{ Win = $w; Op = $op; Def = $def; Rows = $rows; Sure = $sure; Runs = (New-Object System.Collections.ArrayList); Busy = $false; Done = $false; Q = $null }
    foreach ($n in @('NoTitle', 'NoSub', 'NoWarn', 'NoGrid', 'NoTimeBox', 'NoDelay', 'NoForce', 'NoMsgBox', 'NoMsgL', 'NoMsg', 'NoRelay', 'NoSureBox', 'NoSureL', 'NoSure', 'NoStatus', 'NoCmd', 'NoClose', 'NoRun')) { $d[$n] = $w.FindName($n) }
    $state.NetOp = $d
    $cnt = Get-NetWord $rows.Count 'računar' 'računara' 'računara'
    $d.NoTitle.Text = "$($def.T): " + $(if ($rows.Count -eq 1) { $(if ([string]$rows[0]['Naziv']) { [string]$rows[0]['Naziv'] } else { [string]$rows[0]['IP'] }) } else { $cnt })
    $d.NoSub.Text = $(if ($skip.Count) { "Preskočeno: $($skip -join ', ')." } else { '' }); Show-Visible $d.NoSub ($skip.Count -gt 0)
    $busyP = @($rows | Where-Object { [string]$_['Korisnik'] })
    if ($def.Danger -and $busyP.Count) { $d.NoWarn.Text = "U Pantheonu trenutno radi: $(@($busyP | Select-Object -First 8 | ForEach-Object { [string]$_['Korisnik'] }) -join ', ')$(if ($busyP.Count -gt 8) { " i još $($busyP.Count - 8)" }). Nesačuvan rad može da se izgubi."; Show-Visible $d.NoWarn $true }
    $t = New-Object System.Data.DataTable
    foreach ($c in 'Racunar', 'IP', 'Lokacija', 'Rezultat') { [void]$t.Columns.Add($c, [string]) }
    foreach ($r in $rows) { [void]$t.Rows.Add(@([string]$r['Naziv'], [string]$r['IP'], [string]$r['Lokacija'], '')) }
    $d.Table = $t
    [void]$d.NoGrid.Columns.Add((New-CerColumn $w 'Racunar' 'Računar' 1.1)); [void]$d.NoGrid.Columns.Add((New-CerColumn $w 'IP' 'IP adresa' 0.8))
    [void]$d.NoGrid.Columns.Add((New-CerColumn $w 'Lokacija' 'Lokacija' 0.9)); [void]$d.NoGrid.Columns.Add((New-CerColumn $w 'Rezultat' 'Rezultat' 2.6 $true))
    $d.NoGrid.ItemsSource = $t.DefaultView
    Show-Visible $d.NoTimeBox ([bool]$def.Danger); Show-Visible $d.NoMsgBox ([bool]$def.Danger -or $op -eq 'msg')
    if ($def.Danger) {
        foreach ($x in $NetOpDelays) { [void]$d.NoDelay.Items.Add($x[1]) }; $d.NoDelay.SelectedIndex = 2
        $d.NoMsg.Text = $(if ($op -eq 'off') { 'IT služba: računar će se ugasiti. Sačuvajte svoj rad.' } else { 'IT služba: računar će se restartovati. Sačuvajte svoj rad.' })
    }
    if ($sure) { $d.NoSureL.Text = "Ovo je server (ili je u serverskoj mreži). Za potvrdu upiši: $sure"; Show-Visible $d.NoSureBox $true }
    if ($op -eq 'wake') {
        $d.Relay = Get-NetRelays $rows
        $nm = @($d.Relay.Values | ForEach-Object { $_.Name } | Sort-Object -Unique)
        if ($nm.Count) { $d.NoRelay.Content = "Pošalji signal i sa upaljenog računara na istoj lokaciji ($($nm -join ', '))"; $d.NoRelay.IsChecked = $true; Show-Visible $d.NoRelay $true
                         $d.NoRelay.ToolTip = 'Ruteri obično ne propuštaju ovaj signal između lokacija. Na tom računaru se samo jednom pošalje signal; ništa se ne instalira i ne upisuje.' }
        $d.NoStatus.Text = 'Radi samo ako je Wake-on-LAN uključen u BIOS-u i Windowsu tog računara i ako je povezan kablom.'
    }
    $d.NoRun.Content = $def.Run
    if ($def.Danger) { $d.NoRun.Style = $w.FindResource('DangerButton') }
    $d.NoMsg.Add_TextChanged({ Update-NetOpButtons }); $d.NoSure.Add_TextChanged({ Update-NetOpButtons })
    $d.NoRun.Add_Click({ Start-NetOp })
    $d.Timer = New-Object System.Windows.Threading.DispatcherTimer; $d.Timer.Interval = [TimeSpan]::FromMilliseconds(150)
    $d.Timer.Add_Tick({ Update-NetOpPoll })
    $w.Add_Closed({
        $x = $state.NetOp
        if ($null -ne $x) { $x.Timer.Stop(); foreach ($r in @($x.Runs)) { Add-CerOrphan $r.Ps $r.H } }      # poslate komande se zavrsavaju i kad se prozor zatvori
    })
    Update-NetOpButtons
    if ($op -eq 'info') { $w.Add_ContentRendered({ if ($null -ne $state.NetOp -and -not $state.NetOp.Done) { Start-NetOp } }) }
    try { [void]$w.ShowDialog() } finally { $state.NetOp = $null }
}
# za paljenje: po lokaciji jedan upaljen racunar (sa nazivom, ne server)
function Get-NetRelays($rows) {
    $h = @{}
    foreach ($r in $rows) {
        $id = [int]$r['Net']; if ($h.ContainsKey($id)) { continue }
        foreach ($x in $state.Net.Table.Rows) {
            if ([int]$x['Net'] -eq $id -and [string]$x['Vrsta'] -eq 'Računar' -and [string]$x['Naziv'] -and [string]$x['Izvor'] -ne 'ranije' -and -not (Test-NetIsServer $x) -and -not (Get-NetOpBlock $x)) { $h[$id] = @{ Ip = [string]$x['IP']; Name = [string]$x['Naziv'] }; break }
        }
    }
    return $h
}
# tekst za msg.exe / prozor gasenja: bez navodnika, novih redova i pocetnog @ ili / (msg.exe ih tumaci)
function Get-NetCleanMsg([string]$s) { return ((($s -replace '["\x00-\x1f]', ' ') -replace '\s+', ' ').Trim() -replace '^[@/\s]+', '') }
function Update-NetOpButtons {
    $d = $state.NetOp
    if ($null -eq $d) { return }
    $ok = -not $d.Busy
    if ($d.Op -eq 'msg' -and -not (Get-NetCleanMsg $d.NoMsg.Text)) { $ok = $false }
    if ($d.Sure -and $d.NoSure.Text.Trim() -ine $d.Sure) { $ok = $false }
    if ($d.Done -and $d.Op -ne 'info' -and $d.Op -ne 'msg') { $ok = $false }
    $d.NoRun.IsEnabled = $ok
    $d.NoClose.Content = $(if ($d.Done -or $d.Busy) { 'Zatvori' } else { 'Otkaži' })
}
function Start-NetOp {
    $d = $state.NetOp
    if ($null -eq $d -or $d.Busy -or -not $d.NoRun.IsEnabled) { return }
    $srvs = @(Get-NetSrvs $state.Net.Via); $v = $state.Net.Via
    $acc = $(if ($v.UserR -and $v.PassR) { @{ User = $v.UserR; Pass = $v.PassR } } else { $srvs[0] })
    $sec = 0; if ($d.Def.Danger) { $sec = [int]$NetOpDelays[[Math]::Max(0, $d.NoDelay.SelectedIndex)][0] }
    $what = $(if ($d.Op -eq 'restart') { 'Restart' } else { 'Gašenje' })
    $o = @{ Msg = (Get-NetCleanMsg $d.NoMsg.Text); Secs = $sec; Force = ($d.NoForce.IsChecked -eq $true); Done = $(if ($sec) { "$what u $((Get-Date).AddSeconds($sec).ToString('HH:mm'))." } else { "$what je pokrenut$(if ($d.Op -eq 'off') { 'o' })." }) }
    if ($d.Op -eq 'abort') { $o.Done = 'Otkazano.' }
    $dir = New-Object System.Collections.ArrayList; $via = New-Object System.Collections.ArrayList
    foreach ($r in $d.Rows) {
        $x = @{ Ip = [string]$r['IP']; Name = [string]$r['Naziv']; Mac = [string]$r['MAC']; Bcast = ''; RelayIp = ''; RelayName = '' }
        if ($d.Op -eq 'wake') {
            $net = $state.Net.Nets[[int]$r['Net']]
            $x.Bcast = $(if ($net.Big) { $x.Ip.Substring(0, $x.Ip.LastIndexOf('.')) + '.255' } else { ConvertTo-NetIp ($net.To + 1) })
            if ($d.NoRelay.IsChecked -eq $true -and $d.Relay.ContainsKey([int]$r['Net'])) { $y = $d.Relay[[int]$r['Net']]; $x.RelayIp = $y.Ip; $x.RelayName = $y.Name }
        }
        if (Test-NetDirectIp ([long]$r['IpN'])) { [void]$dir.Add($x) } else { [void]$via.Add($x) }
    }
    foreach ($r in $d.Table.Rows) { $r['Rezultat'] = 'Čekam...' }
    $d.Q = New-Object 'System.Collections.Concurrent.ConcurrentQueue[object]'
    foreach ($g in @(@($dir, @()), @($via, $srvs))) {
        if ($g[0].Count -eq 0) { continue }
        $ps = [PowerShell]::Create()
        [void]$ps.AddScript($NetOpsClient.ToString()).AddArgument([object[]]$g[1]).AddArgument($acc.User).AddArgument($acc.Pass).AddArgument($NetOpsWork.ToString()).AddArgument($g[0].ToArray()).AddArgument($d.Op).AddArgument($o).AddArgument($NetOpsCs).AddArgument($d.Q)
        [void]$d.Runs.Add(@{ Ps = $ps; H = $ps.BeginInvoke(); Ips = @($g[0] | ForEach-Object { $_.Ip }) })
    }
    $d.Busy = $true; $d.OkN = 0; $d.Secs = $sec
    Write-AuditLog "RADNJA   $($d.Def.Big): $(@($d.Rows | ForEach-Object { "$([string]$_['Naziv']) [$([string]$_['IP'])]" }) -join ', ')$(if ($d.Def.Danger) { " za $sec s$(if ($o.Force) { ', prisilno' })" })"
    Set-Msg $d.NoStatus 'Radim...' 'muted' -NoToast
    Update-NetOpButtons
    $d.Timer.Start()
}
function Update-NetOpPoll {
    $d = $state.NetOp
    if ($null -eq $d) { return }
    $fin = (@($d.Runs | Where-Object { -not $_.H.IsCompleted }).Count -eq 0)
    $m = $null
    while ($d.Q.TryDequeue([ref]$m)) {
        foreach ($r in @($d.Table.Select("IP = '$([string]$m.Ip)'"))) { $r['Rezultat'] = [string]$m.Text; if (-not [string]$r['Racunar'] -and $m.Name) { $r['Racunar'] = [string]$m.Name } }
        if ($m.Ok) { $d.OkN++ }
        $h = $state.Net.Hosts[[string]$m.Ip]
        if ($d.Op -eq 'info' -and $m.Ok -and $null -ne $h) {                  # MAC treba za paljenje, pa se pamti
            if ($m.Mac) { $h.Row['MAC'] = [string]$m.Mac; if (-not $state.Net.Names.ContainsKey([string]$m.Ip)) { $state.Net.Names[[string]$m.Ip] = @{} }; $state.Net.Names[[string]$m.Ip].Mac = [string]$m.Mac }
            if (-not [string]$h.Row['Naziv'] -and $m.Name) { $h.Row['Naziv'] = ([string]$m.Name).ToUpperInvariant(); $h.Row['Izvor'] = 'računar' }
            if ($m.Os) { $h.Row['Sistem'] = [string]$m.Os }
        }
    }
    if (-not $fin) { return }
    $d.Timer.Stop()
    $errs = New-Object System.Collections.ArrayList
    foreach ($x in @($d.Runs)) {
        $r = $null
        try { $o = $x.Ps.EndInvoke($x.H); if ($null -ne $o -and $o.Count) { $r = $o[$o.Count - 1] } } catch { $r = @{ Ok = $false; Errs = @(@{ Srv = ''; Error = $_.Exception.Message; Code = 0 }) } }
        try { $x.Ps.Dispose() } catch { }
        if ($null -ne $r -and -not $r.Ok) { foreach ($e in $r.Errs) { [void]$errs.Add($e) } }
    }
    $d.Runs.Clear(); $d.Busy = $false; $d.Done = $true
    foreach ($r in $d.Table.Rows) { if ([string]$r['Rezultat'] -eq 'Čekam...') { $r['Rezultat'] = 'Nema odgovora - provjeri stanje računara.' } }
    Show-Visible $d.NoCmd $false
    if ($errs.Count) {
        $e = Join-NetViaErrors $errs
        Set-Msg $d.NoStatus $e.Text 'err' -NoToast; $d.NoCmd.Text = $e.Cmd; Show-Visible $d.NoCmd ([bool]$e.Cmd)
        $d.Done = $false
    } else {
        $n = $d.Table.Rows.Count
        $t = $(if ($d.OkN -eq $n) { 'Završeno.' } else { "Uspjelo: $($d.OkN) od $n." })
        if ($d.Op -eq 'wake' -and $d.OkN) { $t += ' Sačekaj 1-2 minuta, pa skeniraj lokaciju.' }
        if ($d.Def.Danger -and $d.OkN -and $d.Secs) { $t += ' Dok vrijeme ne istekne, možeš ga otkazati: desni klik - Otkaži zakazano gašenje.' }
        Set-Msg $d.NoStatus $t $(if ($d.OkN -eq $n) { 'ok' } else { 'warn' }) -NoToast
    }
    Write-AuditLog "RADNJA   $($d.Def.Big): uspjelo $($d.OkN) od $($d.Table.Rows.Count)"
    if ($d.Op -eq 'info') { Save-NetKnown }
    Update-NetOpButtons
}
# udaljena radna povrsina; lokacija do koje ovaj racunar ne moze direktno: otvara se server, a naziv racunara je u medjuspremniku
function Open-NetRdp {
    $r = @(Get-NetSelRows)[0]
    if ($null -eq $r) { return }
    $n = $(if ([string]$r['Naziv']) { [string]$r['Naziv'] } else { [string]$r['IP'] })
    $to = [string]$r['IP']
    if (-not (Test-NetDirectIp ([long]$r['IpN']))) {
        $sv = @(Get-NetSrvs $state.Net.Via)
        if ($sv.Count -and -not (Get-NetOpBlock $r)) {
            $to = $sv[0].Srv
            try { [System.Windows.Clipboard]::SetText($n) } catch { }
            Set-Msg $ntStatus "Otvaram server $to. Naziv $n je kopiran - zalijepi ga na serveru u Remote Desktop Connection." 'ok'
        }
    }
    if ($to -notmatch '^[\w.-]+$') { return }
    try { Start-Process -FilePath 'mstsc.exe' -ArgumentList "/v:$to" } catch { Set-Msg $ntStatus ('Udaljena radna površina se ne može otvoriti: ' + $_.Exception.Message) 'err' }
}

# ---------- desni klik ----------
$ntPopCtx = $ntWin.FindName('PopCtxNt'); $ntMnuCtx = $ntWin.FindName('MnuCtxNt')
$state.NetCtx = @{
    Rdp     = (Add-CerMenuItem $ntWin $ntPopCtx $ntMnuCtx ([string][char]0xE8AF) 'Udaljena radna površina' '' '' { Open-NetRdp })
    info    = (Add-CerMenuItem $ntWin $ntPopCtx $ntMnuCtx ([string][char]0xE946) 'Podaci o računaru' '' '' { Show-NetOp 'info' })
    msg     = (Add-CerMenuItem $ntWin $ntPopCtx $ntMnuCtx ([string][char]0xE8BD) 'Pošalji poruku...' '' '' { Show-NetOp 'msg' })
}
Add-CerMenuSep $ntMnuCtx
$state.NetCtx.restart = (Add-CerMenuItem $ntWin $ntPopCtx $ntMnuCtx ([string][char]0xE777) 'Restartuj...' '' '' { Show-NetOp 'restart' })
$state.NetCtx.off     = (Add-CerMenuItem $ntWin $ntPopCtx $ntMnuCtx ([string][char]0xE7E8) 'Ugasi...' '' '' { Show-NetOp 'off' })
$state.NetCtx.abort   = (Add-CerMenuItem $ntWin $ntPopCtx $ntMnuCtx ([string][char]0xE711) 'Otkaži zakazano gašenje...' '' '' { Show-NetOp 'abort' })
$state.NetCtx.wake    = (Add-CerMenuItem $ntWin $ntPopCtx $ntMnuCtx ([string][char]0xE945) 'Upali...' '' '' { Show-NetOp 'wake' })
$state.NetCtx.Forget  = (Add-CerMenuItem $ntWin $ntPopCtx $ntMnuCtx ([string][char]0xE74D) 'Ukloni sa spiska ugašenih' '' '' { Remove-NetKnown @(Get-NetSelRows) })
Initialize-CerGridMenu $ntGrid $ntPopCtx {
    $rows = @(Get-NetSelRows); $c = $state.NetCtx
    $on = @($rows | Where-Object { [string]$_['Vrsta'] -eq 'Računar' }).Count; $off = @($rows | Where-Object { [string]$_['Vrsta'] -eq 'Ugašen' }).Count
    $adm = [bool]$Perm.SSMS
    $why = $(if (-not $adm) { 'Samo administrator.' } else { 'Označi upaljen računar.' })
    foreach ($k in 'info', 'msg', 'restart', 'off', 'abort') { Set-CerMenuItemState $c[$k] ($adm -and $on -gt 0) $why }
    Set-CerMenuItemState $c.Rdp ($rows.Count -eq 1 -and $on -eq 1) 'Označi jedan upaljen računar.'
    Set-CerMenuItemState $c.wake ($adm -and $off -gt 0) $(if ($adm) { 'Označi ugašen računar (prikaz Ugašeni).' } else { $why })
    Set-CerMenuItemState $c.Forget ($off -gt 0) 'Samo za ugašene računare.'
}
