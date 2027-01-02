#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Runs the script against simulated ESX hosts. New-SSHSession is replaced, and the output of the commands has the
# format of ESX 9.0.2. All addresses are fictional.

BeforeAll {
    . (Join-Path $PSScriptRoot 'TestWorkbook.ps1')
    $ScriptFile = Join-Path (Split-Path $PSScriptRoot -Parent) 'Test-VcfFirewallPorts.ps1'

    # A stretched cluster with one host per zone and witness traffic on vmk0, and a witness with vSAN on its management port
    $NameValues = @{
        mgmt_domain_deployment_type_chosen = 'VMware Cloud Foundation'; vcf_granular_option_chosen = 'Deploy a new VCF fleet'; input_mgmt_sddc_domain = 'test-m01'
        mgmt_stretched_cluster_result = 'Included'; wld_domain_result = 'Excluded'; mgmt_principal_storage_chosen = 'vSAN-ESA'
        input_mgmt_az1_host1_mgmt_ip = '192.0.2.101'; input_mgmt_az2_host1_mgmt_ip = '192.0.2.201'
        input_mgmt_az1_vsan_pool_start_ip = '198.51.100.11'; input_mgmt_az1_vsan_pool_end_ip = '198.51.100.14'; input_mgmt_az1_vsan_gateway_cidr = '198.51.100.1/26'
        input_mgmt_az2_vsan_pool_start_ip = '198.51.100.71'; input_mgmt_az2_vsan_pool_end_ip = '198.51.100.74'; input_mgmt_az2_vsan_gateway_cidr = '198.51.100.65/26'
        input_mgmt_witness_ip = '203.0.113.200'
    }

    function New-Node([string]$Name, [hashtable[]]$Ports) {
        @{ Name = $Name; Ports = $Ports; Connections = @(); Listen = @(@('tcp', 2233), @('udp', 12321)); ClosedSets = @(); AllowedIp = 'All'; Garbled = @(); Empty = @(); FailOnce = @(); Switches = @(@{ Name = 'vSwitch0'; Uplinks = 'vmnic0'; Groups = [ordered]@{ 'Management Network' = 0 } }); Dvs = ''; Stuck = $false; NoGateway = $false }
    }
    function New-World {
        # The network: which flows are blocked, and what every host is like. Tests change it before the run.
        $Global:World = @{
            Nodes     = @{
                '192.0.2.101'   = New-Node 'esx-01a' @(@{ Vmk = 'vmk0'; Ip = '192.0.2.101'; Types = @('witness'); Mtu = 1500 }, @{ Vmk = 'vmk2'; Ip = '198.51.100.11'; Mask = '255.255.255.192'; Types = @('vsan'); Mtu = 9000 })
                '192.0.2.201'   = New-Node 'esx-01b' @(@{ Vmk = 'vmk0'; Ip = '192.0.2.201'; Types = @('witness'); Mtu = 1500 }, @{ Vmk = 'vmk2'; Ip = '198.51.100.71'; Mask = '255.255.255.192'; Types = @('vsan'); Mtu = 9000 })
                '203.0.113.200' = New-Node 'witness' @(@{ Vmk = 'vmk0'; Ip = '203.0.113.200'; Types = @('vsan'); Mtu = 1500 })
            }
            Blocked   = @()      # 'source>destination protocol port', with wildcards
            WrongPort = @()      # sources whose packets leave through another vmkernel port
            NoReply   = @()      # the way back is blocked
            Silent    = @()      # addresses where services do not answer
            NcText    = $true    # false: nc gives no useful text
            Traffic   = @()      # normal UDP traffic: source, destination, port
            PathMtu   = 9000
            InUse     = @()      # addresses of something that is not one of the hosts
            BadLogin  = @(); Offline = @()
            Packets   = New-Object System.Collections.Generic.List[object]
            Commands  = New-Object System.Collections.Generic.List[string]
            Closed    = 0
        }
    }

    function Global:Get-SimNode([string]$Ip) { $Global:World.Nodes.Values | Where-Object { $_.Ports.Ip -contains $Ip } | Select-Object -First 1 }
    function Global:Send-SimPacket([string]$From, [string]$To, [string]$Protocol, [int]$Port) {
        # Registers one packet and returns the answer: ok, refused or none
        $w = $Global:World
        $blocked = [bool]@($w.Blocked | Where-Object { "$From>$To $Protocol $Port" -like $_ }).Count
        $target = Get-SimNode $To
        $set = if ($Protocol -eq 'UDP') { 'cmmds' } else { 'rdt' }
        $hostDrop = $Protocol -ne 'ICMP' -and $target.ClosedSets -contains $set
        $arrives = -not $blocked -and -not $hostDrop
        $listens = $Protocol -ne 'TCP' -or @($target.Listen | Where-Object { $_[0] -eq 'tcp' -and $_[1] -eq $Port }).Count
        $back = $arrives -and $w.NoReply -notcontains "$From>$To" -and $w.Silent -notcontains $To
        $w.Packets.Add(@{ From = $From; To = $To; Protocol = $Protocol; Port = $Port; Left = $From -notin $w.WrongPort; Arrives = $arrives; Back = $back; Listens = $listens; Silent = $w.Silent -contains $To; AtSwitch = -not $blocked })
        if (-not $back) { return 'none' }
        if ($listens) { return 'ok' }
        return 'refused'
    }
    function Global:Get-SimOutput($Node, [string]$Command) {
        $w = $Global:World
        if ($Node.Empty -contains $Command) { return '' }
        if ($Node.FailOnce -contains $Command) { $Node.FailOnce = @(); return "Unable to get connection list: Unable to Get Instance List: Failure: VSI node (117:VSI_NODE_net_tcpip_instances_connections_tcp) `n" }
        foreach ($g in $Node.Garbled) { if ($Command -like $g) { return "Unknown command or namespace`n" } }
        switch -Regex ($Command) {
            '^esxcli system hostname get' { return "   Domain Name: example.com`n   Fully Qualified Domain Name: $($Node.Name).example.com`n   Host Name: $($Node.Name)`n" }
            '^esxcli system version get' { return "   Product: VMware ESXi`n   Version: 9.0.2`n   Build: Releasebuild-25148076`n" }
            '^esxcli vsan network list' {
                return (@(foreach ($p in $Node.Ports) { foreach ($type in $p.Types) { "Interface`n   VmkNic Name: $($p.Vmk)`n   IP Protocol: IP`n   Agent Group Multicast Port: 23451`n   Host Unicast Channel Bound Port: 12321`n   Multicast TTL: 5`n   Traffic Type: $type`n" } }) -join "`n")
            }
            '^esxcli network ip interface ipv4 address list' {
                $rows = foreach ($p in $Node.Ports) { '{0,-5}  {1,-12}  {2,-15}  {3,-15}  STATIC        {4,-10}     false' -f $p.Vmk, $p.Ip, $(if ($p.Mask) { $p.Mask } else { '255.255.255.0' }), '192.0.2.255', '192.0.2.1' }
                return "Name   IPv4 Address  IPv4 Netmask     IPv4 Broadcast   Address Type  Gateway     DHCP DNS`n-----  ------------  ---------------  ---------------  ------------  ----------  --------`n$($rows -join "`n")`nvmk50  169.254.1.1   255.255.0.0      169.254.255.255  STATIC        0.0.0.0        false`n"
            }
            '^esxcli network ip interface list' { return (@(foreach ($p in $Node.Ports) { "$($p.Vmk)`n   Name: $($p.Vmk)`n   MAC Address: 00:50:56:00:00:01`n   Enabled: true`n   Portset: $(if ($Node.Dvs) { 'DvsPortset-0' } else { 'vSwitch0' })`n   Portgroup: $(if ($p.Group) { $p.Group } else { 'Management Network' })`n   MTU: $($p.Mtu)`n   TSO MSS: 65535`n" }) -join "`n") }
            '^esxcli network ip connection list' {
                $own = ($Node.Ports | Where-Object { $_.Types -contains 'vsan' } | Select-Object -First 1).Ip
                $rows = @(foreach ($l in $Node.Listen) { if ($l[0] -eq 'tcp') { "tcp         0       0  ${own}:$($l[1])                  0.0.0.0:0            LISTEN        2099480  newreno  vsanmgmtd-worke" } else { "udp         0       0  ${own}:$($l[1])                 0.0.0.0:0                          2099480           vsanmgmtd-worke" } })
                $rows += @(foreach ($c in $Node.Connections) { "tcp         0     208  $c     ESTABLISHED   2106202  newreno  rdtNetworkWorld" })
                return "Proto  Recv Q  Send Q  Local Address  Foreign Address  State  World ID  CC Algo  World Name`n$($rows -join "`n")`nudp         0       0  224.1.2.3:12345                  0.0.0.0:0                          2099480           vsanmgmtd-worke`n"
            }
            '^esxcli network firewall get' { return "   Default Action: DROP`n   Enabled: true`n   Loaded: true`n" }
            '^esxcli network firewall ruleset list' { return "Name   Enabled  Enable/Disable configurable  Allowed IP configurable`n-----  -------  ---------------------------  -----------------------`n" + (@('rdt', 'cmmds', 'vsanmgmt' | ForEach-Object { "{0,-9}  {1,7}                         true                     true" -f $_, $(if ($_ -in $Node.ClosedSets) { 'false' } else { 'true' }) }) -join "`n") }
            '^esxcli network firewall ruleset rule list' {
                $rows = foreach ($direction in 'Inbound ', 'Outbound') {
                    "vsanmgmt                       $direction   TCP       Dst              8080      8080"
                    foreach ($port in 2233, 12443, 1564, 1565, 5201) { "rdt                            $direction   TCP       Dst              $port      $port" }
                    foreach ($port in 12345, 23451, 12321, 5201) { "cmmds                          $direction   UDP       Dst             $port     $port" }
                }
                return "Ruleset  Direction  Protocol  Port Type  Port Begin  Port End`n-------  ---------  --------  ---------  ----------  --------`n$($rows -join "`n")`n"
            }
            '^esxcli network firewall ruleset allowedip list' { return "Ruleset  Allowed IP Addresses`n-------  --------------------`nrdt                            $($Node.AllowedIp)`ncmmds                          $($Node.AllowedIp)`n" }
            '^esxcli network vswitch standard list' { return (@(foreach ($s in $Node.Switches) { "$($s.Name)`n   Name: $($s.Name)`n   Class: cswitch`n   MTU: 1500`n   Uplinks: $($s.Uplinks)`n   Portgroups: $(@($s.Groups.Keys) -join ', ')`n" }) -join "`n") }
            '^esxcli network vswitch dvs vmware list' { return $Node.Dvs }
            '^esxcli network nic list' { return "Name    PCI Device    Driver  Admin Status  Link Status  Speed  Duplex  MAC Address         MTU  Description`n------  ------------  ------  ------------  -----------  -----  ------  -----------------  ----  -----------`nvmnic0  0000:03:00.0  nvmxn   Up            Up           25000  Full    00:50:56:00:00:01  1500  Nic`nvmnic2  0000:04:00.0  nvmxn   Up            Up           25000  Full    00:50:56:00:00:02  1500  Nic`nvmnic3  0000:05:00.0  nvmxn   Up            Down             0  Half    00:50:56:00:00:03  1500  Nic`n" }
            '^esxcli network vswitch standard portgroup list' { return "Name                Virtual Switch  Active Clients  VLAN ID`n------------------  --------------  --------------  -------`n" + (@(foreach ($s in $Node.Switches) { foreach ($g in $s.Groups.Keys) { '{0,-18}  {1,-14}  {2,14}  {3,7}' -f $g, $s.Name, 1, $s.Groups[$g] } }) -join "`n") }
            '^esxcli network ip neighbor list' { return "Neighbor     Mac Address        Vmknic    Expiry  State  Type`n-----------  -----------------  ------  --------  -----  -------`n192.0.2.1    00:50:56:00:00:99  vmk0    1190 sec         Unknown`n" + $(if (-not $Node.NoGateway) { @(foreach ($p in $Node.Ports) { if ($p.Gateway) { "$($p.Gateway)  00:50:56:00:00:98  $($p.Vmk)    1190 sec         Unknown" } }) -join "`n" }) }
            '^esxcli network vswitch standard add -v (\S+)$' { $Node.Switches += @{ Name = $Matches[1]; Uplinks = ''; Groups = [ordered]@{} }; return '' }
            '^esxcli network vswitch standard uplink add -u (\S+) -v (\S+)$' { $nic = $Matches[1]; $name = $Matches[2]; ($Node.Switches | Where-Object { $_.Name -eq $name }).Uplinks = $nic; return '' }
            "^esxcli network vswitch standard portgroup add -p (\S+) -v '(.+)'$" { $group = $Matches[1]; $name = $Matches[2]; ($Node.Switches | Where-Object { $_.Name -eq $name }).Groups[$group] = 0; return '' }
            '^esxcli network vswitch standard portgroup set -p (\S+) -v (\d+)$' { foreach ($s in $Node.Switches) { if ($s.Groups.Contains($Matches[1])) { $s.Groups[$Matches[1]] = [int]$Matches[2] } }; return '' }
            '^esxcli network ip interface add -i (\S+) -p (\S+) -m (\d+)$' { $Node.Ports += @{ Vmk = $Matches[1]; Group = $Matches[2]; Mtu = [int]$Matches[3]; Types = @(); Ip = '0.0.0.0' }; return '' }
            '^esxcli network ip interface ipv4 set -i (\S+) -t static -I (\S+) -N (\S+) -g (\S+)$' { $m = $Matches; $p = $Node.Ports | Where-Object { $_.Vmk -eq $m[1] }; $p.Ip = $m[2]; $p.Mask = $m[3]; $p.Gateway = $m[4]; return '' }
            '^esxcli network ip interface remove -p (\S+); esxcli network vswitch standard portgroup remove' {
                if ($Node.Stuck) { return 'Unable to remove' }
                $name = $Matches[1]
                $Node.Ports = @($Node.Ports | Where-Object { $_.Group -ne $name }); foreach ($s in $Node.Switches) { $s.Groups.Remove($name) }
                if ($Command -match '; esxcli network vswitch standard remove -v (\S+)$') { $own = $Matches[1]; $Node.Switches = @($Node.Switches | Where-Object { $_.Name -ne $own }) }
                return ''
            }
            "^trap '' HUP" { return '' }
            '^vmkping -I (\S+) -c 2 -W 1 (\S+) 2>&1$' { $there = [bool](Get-SimNode $Matches[2]) -or $w.InUse -contains $Matches[2]; return "2 packets transmitted, $(if ($there) { 2 } else { 0 }) packets received, $(if ($there) { 0 } else { 100 })% packet loss" }
            '^set -f; \(r=\$\(pktcap-uw' {
                return (@(foreach ($m in [regex]::Matches($Command, 'pktcap-uw --vmk (\S+) --dir 1 --srcip (\S+) --dst(udp)?port (\d+) -c 1 ')) {
                            $ip = ($Node.Ports | Where-Object { $_.Vmk -eq $m.Groups[1].Value }).Ip; $from = $m.Groups[2].Value; $port = $m.Groups[4].Value
                            $protocol = if ($m.Groups[3].Success) { 'UDP' } else { 'TCP' }
                            $seen = @($w.Packets | Where-Object { $_.AtSwitch -and $_.From -eq $from -and $_.To -eq $ip -and $_.Protocol -eq $protocol -and $_.Port -eq $port }).Count
                            "@@ $protocol $port $from The name of the vmk is $($m.Groups[1].Value). The session filter source IP address is $from. The session filter destination $protocol port is $port. No server port specifed, select 63857 as the port. Listen on port 63857. Accept... $(if ($seen) { '07:24:44.539647[1] Captured at PortOutput point, TSO not enabled, length 74. Dumped 1 packet to console, dropped 0 packets. Done.' } else { 'running' }) "
                        }) -join "`n")
            }
            '^tcpdump-uw .*-i (vmk\d+)' {
                $vmk = $Matches[1]; $ip = ($Node.Ports | Where-Object { $_.Vmk -eq $vmk }).Ip; $lines = @()
                $all = $w.Packets.ToArray() + @(foreach ($t in $w.Traffic) { 1..5 | ForEach-Object { @{ From = $t[0]; To = $t[1]; Protocol = 'UDP'; Port = $t[2]; Left = $true; Arrives = -not @($w.Blocked | Where-Object { "$($t[0])>$($t[1]) UDP $($t[2])" -like $_ }).Count } } })
                foreach ($p in $all) {
                    # The answer to a TCP packet: at the destination when it leaves, at the source when it comes back
                    if ($p.Protocol -eq 'TCP' -and (($p.From -eq $ip -and $p.Back) -or ($p.To -eq $ip -and $p.Arrives -and -not $p.Silent))) {
                        $lines += "06:45:51.401700 IP $($p.To).$($p.Port) > $($p.From).60247: Flags [$(if ($p.Listens) { 'S.E' } else { 'R.' })], seq 1, ack 2, win 65535, length 0"
                    }
                    if (-not (($p.From -eq $ip -and $p.Left) -or ($p.To -eq $ip -and $p.Arrives))) { continue }
                    $lines += switch ($p.Protocol) {
                        'TCP' { "06:45:51.401634 IP $($p.From).60247 > $($p.To).$($p.Port): Flags [SEW], seq 3007080021, win 65535, options [mss 7960], length 0" }
                        'UDP' { "06:45:59.127813 IP $($p.From).52915 > $($p.To).$($p.Port): UDP, length 5" }
                        'ICMP' { "06:45:59.127813 IP $($p.From) > $($p.To): ICMP echo request, id 1, seq 0, length 64" }
                    }
                }
                return "tcpdump-uw: verbose output suppressed, use -v[v]... for full protocol decode`nlistening on $vmk, link-type EN10MB (Ethernet), snapshot length 262144 bytes`n$($lines -join "`n")`n`n$($lines.Count) packets captured`n$($lines.Count) packets received by filter`n0 packets dropped by kernel`n"
            }
            'wait$' {
                $answer = @(foreach ($m in [regex]::Matches($Command, 'nc -z -v -w 3 -s (\S+) (\S+) (\d+)')) {
                        $to = $m.Groups[2].Value; $port = $m.Groups[3].Value
                        switch (Send-SimPacket $m.Groups[1].Value $to 'TCP' $port) {
                            'ok' { "@@ TCP $port Connection to $to $port port [tcp/*] succeeded!" }
                            'refused' { "@@ TCP $port nc: connect to $to port $port (tcp) failed: Connection refused" }
                            'none' { "@@ TCP $port nc: connect to $to port $port (tcp) timed out: Operation now in progress" }
                        }
                    }
                    foreach ($m in [regex]::Matches($Command, 'nc -u -w 1 -s (\S+) (\S+) (\d+)')) { [void](Send-SimPacket $m.Groups[1].Value $m.Groups[2].Value 'UDP' $m.Groups[3].Value); "@@ UDP $($m.Groups[3].Value) sent" }
                    foreach ($m in [regex]::Matches($Command, 'vmkping -I (\S+) (-d -s (\d+) )?-c 3 -W 2 (\S+)')) {
                        $vmk = $m.Groups[1].Value; $from = ($Node.Ports | Where-Object { $_.Vmk -eq $vmk }).Ip
                        $ok = (Send-SimPacket $from $m.Groups[4].Value 'ICMP' 0) -eq 'ok' -and [int]('0' + $m.Groups[3].Value) + 28 -le $w.PathMtu
                        "@@ $(if ($m.Groups[2].Success) { 'SIZE' } else { 'PING' }) 0 3 packets transmitted, $(if ($ok) { 3 } else { 0 }) packets received, $(if ($ok) { 0 } else { 100 })% packet loss"
                    })
                if (-not $w.NcText) { $answer = $answer -replace '^(@@ TCP \d+).*', '$1 ' }
                return ($answer -join "`n")
            }
        }
        throw "The simulation does not know: $Command"
    }
    function Global:New-SSHSession($ComputerName, $Credential, $ConnectionTimeout, [switch]$AcceptKey) {
        if ($Global:World.Offline -contains $ComputerName) { throw 'Connection failed to establish within 15000 milliseconds.' }
        if ($Global:World.BadLogin -contains $ComputerName -and $Credential.GetNetworkCredential().Password -ne 'other') { throw 'Permission denied (password).' }
        $client = [pscustomobject]@{ Node = $Global:World.Nodes[$ComputerName] }
        $client | Add-Member ScriptMethod CreateCommand {
            param($text)
            $Global:World.Commands.Add($text)
            # A capture gives its output at the end, a test sends its packets at the start
            $command = [pscustomobject]@{ Node = $this.Node; Text = $text; CommandTimeout = $null; Output = $null }
            $command | Add-Member ScriptMethod BeginExecute { if ($this.Text -notmatch '^tcpdump|^set -f; \(r=\$\(pktcap') { $this.Output = Get-SimOutput $this.Node $this.Text }; return 'waiting' }
            $command | Add-Member ScriptMethod EndExecute { param($wait) if ($null -eq $this.Output) { $this.Output = Get-SimOutput $this.Node $this.Text }; return $this.Output }
            $command | Add-Member ScriptMethod Dispose { }
            return $command
        }
        return [pscustomobject]@{ Host = $ComputerName; Session = $client }
    }
    function Global:Remove-SSHSession($SSHSession) { $Global:World.Closed++; $true }

    $Workbook = Join-Path $TestDrive 'workbook.xlsx'
    $cells = @{}; $defined = @{}; $row = 0
    foreach ($key in $NameValues.Keys) { $row++; $cells["C$row"] = $NameValues[$key]; $defined[$key] = "'Values'!`$C`$$row" }
    Write-TestWorkbook -Path $Workbook -Sheets ([ordered]@{ Values = $cells }) -Names $defined
    $Account = New-Object pscredential('root', (ConvertTo-SecureString 'x' -AsPlainText -Force))

    function Invoke-PortTest([hashtable]$Parameters = @{}) {
        Mock Start-Sleep { }
        $all = @{ WorkbookPath = $Workbook; Credential = $Account; Force = $true; OutputFolder = (Join-Path $TestDrive 'out'); CustomRulesPath = '' }
        foreach ($key in $Parameters.Keys) { $all[$key] = $Parameters[$key] }
        if (-not $all.WorkbookPath) { $all.Remove('WorkbookPath') }
        & $ScriptFile @all 6>$null
    }
    function Get-Test($Result, [string]$From, [string]$To, [string]$Protocol, [int]$Port) {
        $Result.Tests | Where-Object { $_.From.Address -eq $From -and $_.To.Address -eq $To -and $_.Protocol -eq $Protocol -and $_.Port -eq $Port }
    }
    $A = '198.51.100.11'; $B = '198.51.100.71'; $W = '203.0.113.200'
    $MA = '192.0.2.101'; $MB = '192.0.2.201'   # the hosts use their management address to the witness
}
AfterAll {
    Remove-Item Function:\New-SSHSession, Function:\Remove-SSHSession, Function:\Get-SimOutput, Function:\Get-SimNode, Function:\Send-SimPacket -ErrorAction SilentlyContinue
    Remove-Variable World -Scope Global -ErrorAction SilentlyContinue
}

Describe 'Results' {
    BeforeAll { New-World }
    It 'judges every case by the packets that arrive' {
        New-World
        $World.Blocked = "$W>$MA TCP 2233", "$A>$B UDP 23451", "$W>$MB UDP 12321", "$B>$A ICMP 0"
        $World.Traffic = @(, @($MA, $W, 12321)) + @(, @($W, $MB, 12321))
        $World.Nodes['192.0.2.201'].Connections = @("${B}:2233     ${A}:53310")
        $World.PathMtu = 1500
        $r = Invoke-PortTest

        # The case of the bringup: open from the host to the witness, blocked the other way
        (Get-Test $r $MA $W TCP 2233).Result | Should -Be 'Open'
        (Get-Test $r $W $MA TCP 2233).Result | Should -Be 'Blocked'
        # Nothing listens, but the packet arrives
        $silent = Get-Test $r $MA $W UDP 12345
        $silent.Result | Should -Be 'Open'; $silent.Evidence | Should -BeLike '*Nothing listens there*'
        (Get-Test $r $MA $W TCP 12443).Result | Should -Be 'Open'
        (Get-Test $r $A $B UDP 23451).Result | Should -Be 'Blocked'
        # Normal traffic is enough, in both ways
        (Get-Test $r $MA $W UDP 12321).Sent | Should -BeFalse
        (Get-Test $r $MA $W UDP 12321).Result | Should -Be 'Open'
        (Get-Test $r $W $MB UDP 12321).Sent | Should -BeFalse
        (Get-Test $r $W $MB UDP 12321).Result | Should -Be 'Blocked'
        (Get-Test $r $A $B TCP 2233).Evidence | Should -BeLike '*1 connection*'
        # Ping: blocked, open, and with a path that is too small for the MTU of both ends
        (Get-Test $r $B $A ICMP 0).Result | Should -Be 'Blocked'
        (Get-Test $r $MA $W ICMP 0).Result | Should -Be 'Open'
        (Get-Test $r $A $B ICMP 0).Result | Should -Be 'Check'
        # The ESX firewall has no rule for 443 here. A packet that arrives still counts.
        (Get-Test $r $A $B TCP 443).Result | Should -Be 'Open'

        ($r.Tests | Where-Object { -not $_.Result }) | Should -BeNullOrEmpty
        ($r.Rules | Where-Object { $_.Result -eq 'Blocked' }).Count | Should -BeGreaterThan 2
        $r.Warnings | Should -BeNullOrEmpty
        $World.Closed | Should -Be 3
        Test-Path $r.File | Should -BeTrue
        $zip = [System.IO.Compression.ZipFile]::OpenRead($r.File)
        try { $reader = New-Object System.IO.StreamReader($zip.GetEntry('xl/worksheets/sheet2.xml').Open()); $sheet = $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
        ([regex]::Matches($sheet, '<row ')).Count | Should -Be (1 + @($r.Tests | Where-Object Result -EQ 'Blocked').Count)
    }
    It 'does not blame the external firewall when it cannot know' {
        New-World
        $World.Blocked = "$MA>$W *"
        $World.WrongPort = @($MA)
        $World.Nodes['192.0.2.201'].ClosedSets = @('rdt')
        $World.NoReply = @("$MB>$W")
        $r = Invoke-PortTest
        $wrong = Get-Test $r $MA $W TCP 2233
        $wrong.Result | Should -Be 'Unknown'; $wrong.Evidence | Should -BeLike '*did not leave through vmk0*'
        $closed = Get-Test $r $W $MB TCP 2233
        $closed.Result | Should -Be 'Open'; $closed.Evidence | Should -BeLike '*ESX firewall of esx-01b.example.com does not allow*'
        $back = Get-Test $r $MB $W TCP 2233
        $back.Result | Should -Be 'Check'; $back.Evidence | Should -BeLike '*way back*'
    }
    It 'judges TCP by the packets, whatever nc says' {
        New-World
        $World.NcText = $false
        $World.Silent = @($B)
        $r = Invoke-PortTest
        (Get-Test $r $MA $W TCP 2233).Evidence | Should -BeLike '*accepted the connection*'
        (Get-Test $r $MA $W TCP 12443).Evidence | Should -BeLike '*Nothing listens there*'
        $silent = Get-Test $r $A $B TCP 2233
        $silent.Result | Should -Be 'Check'; $silent.Evidence | Should -BeLike '*does not answer*'
    }
    It 'does not say that nothing listens when the connections of the host could not be read' {
        New-World
        $World.Nodes['203.0.113.200'].Empty = @('esxcli network ip connection list')
        $r = Invoke-PortTest
        (Get-Test $r $MA $W TCP 12443).Evidence | Should -BeLike '*could not be read*'
        $r.Warnings | Should -BeLike "203.0.113.200: no usable output from 'esxcli network ip connection list'*"
        @($World.Commands -eq 'esxcli network ip connection list').Count | Should -Be 5 -Because 'it tries that host three times'
        $log = Get-Content $r.Log -Raw
        $log | Should -BeLike '*esxcli vsan network list*VmkNic Name: vmk2*'
    }
    It 'tries again when a host answers with an error' {
        New-World
        $World.Nodes['203.0.113.200'].FailOnce = @('esxcli network ip connection list')
        $r = Invoke-PortTest
        (Get-Test $r $MA $W TCP 12443).Evidence | Should -BeLike '*Nothing listens there*'
        $r.Warnings | Should -BeNullOrEmpty
    }
    It 'takes the addresses that the ESX firewall allows into account' {
        New-World
        $World.Blocked = "*>$A TCP 2233", "*>$MA TCP 2233"
        $World.Nodes['192.0.2.101'].AllowedIp = '198.51.100.64/26, 192.0.2.5'
        $r = Invoke-PortTest
        (Get-Test $r $B $A TCP 2233).Result | Should -Be 'Blocked'
        (Get-Test $r $W $MA TCP 2233).Result | Should -Be 'Blocked'
        # Only the address that is not allowed needs the second capture
        $World.Commands -like "*pktcap-uw*--srcip $W --dstport 2233 *" | Should -Not -BeNullOrEmpty
        $World.Commands -like "*pktcap-uw*--srcip $B --dstport 2233 *" | Should -BeNullOrEmpty
    }
    It 'captures in front of an ESX firewall that does not allow the port' {
        New-World
        $World.Nodes['192.0.2.101'].ClosedSets = @('rdt', 'cmmds')
        $World.Blocked = "$B>$A TCP 1564", "$W>$MA UDP 12345", "$MA>$W UDP 12345"
        $r = Invoke-PortTest
        (Get-Test $r $B $A TCP 1564).Result | Should -Be 'Blocked'
        (Get-Test $r $W $MA UDP 12345).Result | Should -Be 'Blocked'
        (Get-Test $r $W $MA UDP 23451).Result | Should -Be 'Open'
        (Get-Test $r $B $A TCP 1565).Result | Should -Be 'Open'
        # The firewall of the source can also be the cause
        $own = Get-Test $r $MA $W UDP 12345
        $own.Result | Should -Be 'Unknown'; $own.Evidence | Should -BeLike '*(outbound)*'

        New-World
        $World.Nodes['192.0.2.101'].ClosedSets = @('rdt'); $World.Nodes['192.0.2.101'].Garbled = @('*pktcap-uw*')
        $r = Invoke-PortTest
        (Get-Test $r $B $A TCP 1564).Result | Should -Be 'Unknown'
    }
    It 'gives Unknown when <What> does not work' -TestCases @(@{ What = 'the capture'; Command = 'tcpdump*' }, @{ What = 'reading the ESX firewall'; Command = 'esxcli network firewall ruleset list' }) {
        param($Command)
        New-World
        $World.Blocked = '* TCP 2233'
        $World.Nodes['203.0.113.200'].Garbled = @($Command)
        $r = Invoke-PortTest
        (Get-Test $r $W $MA TCP 2233).Result | Should -Be 'Unknown'
        (Get-Test $r $A $B TCP 2233).Result | Should -Be 'Blocked'
    }
}

Describe 'vmkernel ports' {
    It 'uses the management port to the witness and the vSAN port between hosts' {
        New-World
        $r = Invoke-PortTest @{ PlanOnly = $true }
        Get-Test $r $MA $W TCP 2233 | Should -Not -BeNullOrEmpty
        Get-Test $r $W $MA TCP 2233 | Should -Not -BeNullOrEmpty
        Get-Test $r $A $W TCP 2233 | Should -BeNullOrEmpty
        Get-Test $r $A $B TCP 2233 | Should -Not -BeNullOrEmpty
        Get-Test $r $MA $MB TCP 2233 | Should -BeNullOrEmpty
        $r.Warnings | Should -BeNullOrEmpty
    }
    It 'warns when a host has no port for witness traffic, and tests what vSAN then uses' {
        New-World
        $World.Nodes['192.0.2.101'].Ports[0].Types = @()
        $r = Invoke-PortTest @{ PlanOnly = $true }
        Get-Test $r $A $W TCP 2233 | Should -Not -BeNullOrEmpty
        Get-Test $r $MA $W TCP 2233 | Should -BeNullOrEmpty
        Get-Test $r $MB $W TCP 2233 | Should -Not -BeNullOrEmpty
        @($r.Warnings).Count | Should -Be 1
        $r.Warnings | Should -BeLike 'esx-01a*no vmkernel port has the traffic type witness, so vmk2 (198.51.100.11)*'
    }
    It 'expects the vSAN port when the witness traffic is shared, <How> a workbook' -TestCases @(@{ How = 'with'; More = @{} }, @{ How = 'without'; More = @{ WorkbookPath = $null; EsxHost = '192.0.2.101', '192.0.2.201'; WitnessHost = '203.0.113.200' } }) {
        param($How, $More)
        New-World
        $World.Nodes['192.0.2.101'].Ports[0].Types = @()
        $r = Invoke-PortTest ($More + @{ PlanOnly = $true; SharedWitnessTraffic = $true })
        Get-Test $r $A $W TCP 2233 | Should -Not -BeNullOrEmpty
        Get-Test $r $W $A TCP 2233 | Should -Not -BeNullOrEmpty
        # The other host does separate it
        @($r.Warnings).Count | Should -Be 1
        $r.Warnings | Should -BeLike 'esx-01b*vmk0 (192.0.2.201) has the traffic type witness*'
    }
    It 'warns when the witness traffic uses an address that is not a management address' {
        New-World
        $World.Nodes['192.0.2.101'].Ports[0].Ip = '192.0.2.55'
        $r = Invoke-PortTest @{ PlanOnly = $true }
        $r.Warnings | Should -BeLike '*vmk0 uses 192.0.2.55 for witness traffic*not in the management addresses*'
    }
    It 'reports a host without vSAN and goes on with the others' {
        New-World
        $World.Nodes['192.0.2.101'].Ports[1].Types = @()
        $r = Invoke-PortTest @{ PlanOnly = $true }
        $r.Warnings | Should -BeLike '*esx-01a.example.com: no vmkernel port*'
        Get-Test $r $MB $W TCP 2233 | Should -Not -BeNullOrEmpty
    }
}

Describe 'Safety' {
    It 'only reads with -PlanOnly' {
        New-World
        $r = Invoke-PortTest @{ PlanOnly = $true }
        $r.Tests.Count | Should -BeGreaterThan 20
        $r.File | Should -BeNullOrEmpty
        $World.Commands | Where-Object { $_ -notmatch '^esxcli [\w ]+ (get|list)$' } | Should -BeNullOrEmpty
        $World.Closed | Should -Be 3
    }
    It 'sends nothing when you do not confirm' {
        New-World
        Mock Read-Host { '' }
        $r = Invoke-PortTest @{ Force = $false }
        $r.File | Should -BeNullOrEmpty
        $World.Commands -match 'tcpdump|nc ' | Should -BeNullOrEmpty
    }
    It 'never uses a command that changes a host' {
        New-World
        [void](Invoke-PortTest)
        $World.Commands -match ' (set|add|remove)\b|vim-cmd|/etc/init.d| -w \S*\.pcap' | Should -BeNullOrEmpty
    }
    It 'only uses commands that are known to work on ESX' {
        New-World
        $World.Nodes['192.0.2.101'].ClosedSets = @('rdt')
        [void](Invoke-PortTest)
        $used = foreach ($c in ($World.Commands -replace "'[^']*'")) { [regex]::Matches($c, '(?:^|\||;|&&|\bdo|(?<!2>)&(?!\d)|\()\s*([a-z][\w-]*)(?=\s|$)') | ForEach-Object { $_.Groups[1].Value } }
        $used | Sort-Object -Unique | Where-Object { $_ -notin 'esxcli', 'tcpdump-uw', 'pktcap-uw', 'nc', 'vmkping', 'grep', 'sleep', 'kill', 'echo', 'wait', 'trap', 'set', 'true', 'for', 'do', 'done' } | Should -BeNullOrEmpty
        $used | Should -Contain 'pktcap-uw'
    }
    It 'goes on without a host that is offline, and closes the other sessions' {
        New-World
        $World.Offline = @('192.0.2.201')
        $r = Invoke-PortTest
        $r.Warnings | Should -BeLike '*192.0.2.201: No SSH connection*'
        Get-Test $r $MA $W TCP 2233 | Should -Not -BeNullOrEmpty
        $World.Closed | Should -Be 2
    }
    It 'asks once for another account when a host refuses the first' {
        New-World
        $World.BadLogin = @('203.0.113.200')
        Mock Get-Credential { New-Object pscredential('root', (ConvertTo-SecureString 'other' -AsPlainText -Force)) }
        Mock Read-Host { 'n' }
        $r = Invoke-PortTest @{ Force = $false }
        Should -Invoke Get-Credential -Times 1 -Exactly
        $r.Hosts.Problem -join '' | Should -BeNullOrEmpty
    }
}

Describe 'Temporary vSAN port' {
    BeforeAll {
        # Before the stretch: the host in zone 2 has only its management port
        function New-EarlyWorld { New-World; $n = $World.Nodes['192.0.2.201']; $n.Ports = @($n.Ports[0]); $n.Ports[0].Types = @(); $n.Listen = @(); $n.ClosedSets = @('rdt', 'cmmds') }
        function Test-Clean { $n = $World.Nodes['192.0.2.201']; @($n.Ports).Count -eq 1 -and @($n.Switches).Count -eq 1 -and @($n.Switches[0].Groups.Keys).Count -eq 1 }
        $T = '198.51.100.74'
        $Temp = @{ TemporaryVsanHost = '192.0.2.201'; TemporaryVsanAddress = "$T/26"; TemporaryVsanGateway = '198.51.100.65'; TemporaryVsanVlan = 1612 }
        $Change = "^esxcli .* (add|set|remove) |^trap '' HUP"
    }
    It 'tests both directions, uses the management port to the witness, and removes the port' {
        New-EarlyWorld
        $World.Blocked = @("$A>$T TCP 2233")
        $r = Invoke-PortTest $Temp
        (Get-Test $r $A $T TCP 2233).Result | Should -Be 'Blocked'
        (Get-Test $r $A $T TCP 12443).Result | Should -Be 'Open'
        (Get-Test $r $T $A TCP 2233).Result | Should -Be 'Open'
        (Get-Test $r $W $MB TCP 2233).Result | Should -Be 'Open'
        Get-Test $r $W $T TCP 2233 | Should -BeNullOrEmpty
        $World.Commands -match 'portgroup set -p vcf-test-\w{6} -v 1612$' | Should -Not -BeNullOrEmpty
        $r.Warnings | Should -BeNullOrEmpty
        Test-Clean | Should -BeTrue
        # The host gets its own clean-up before anything is made
        @($World.Commands -match $Change)[0] | Should -BeLike 'trap*interface remove -p vcf-test-*'
    }
    It 'adds the host to the hosts, and shares the witness traffic when you ask for it' {
        New-EarlyWorld
        $r = Invoke-PortTest ($Temp + @{ WorkbookPath = $null; EsxHost = '192.0.2.101'; WitnessHost = '203.0.113.200'; SharedWitnessTraffic = $true })
        $r.Hosts.Count | Should -Be 3
        (Get-Test $r $W $T TCP 2233).Result | Should -Be 'Open'
        Test-Clean | Should -BeTrue
    }
    It 'changes nothing <When>' -TestCases @(@{ When = 'with -PlanOnly'; More = @{ PlanOnly = $true } }, @{ When = 'when you do not confirm'; More = @{ Force = $false } }) {
        param($When, $More)
        New-EarlyWorld
        Mock Read-Host { '' }
        $r = Invoke-PortTest ($Temp + $More)
        Get-Test $r $A $T TCP 2233 | Should -Not -BeNullOrEmpty
        $World.Commands -match "$Change|vmkping|tcpdump" | Should -BeNullOrEmpty
    }
    It 'removes the port and sends no test packets when <What>' -TestCases @(
        @{ What = 'the gateway is not found'; Set = { $World.Nodes['192.0.2.201'].NoGateway = $true }; Message = '*does not find its gateway*VLAN 1612*' }
        @{ What = 'ESX refuses a step'; Set = { $World.Nodes['192.0.2.201'].Garbled = @('*ipv4 set*') }; Message = '*could not be made*' }) {
        param($What, $Set, $Message)
        New-EarlyWorld
        . $Set
        { Invoke-PortTest $Temp } | Should -Throw $Message
        $World.Commands -match '^esxcli network ip interface add' | Should -Not -BeNullOrEmpty
        $World.Commands -match 'tcpdump' | Should -BeNullOrEmpty
        Test-Clean | Should -BeTrue
    }
    It 'says so when the port cannot be removed' {
        New-EarlyWorld
        $World.Nodes['192.0.2.201'].Stuck = $true
        $r = Invoke-PortTest $Temp
        $r.Warnings | Should -BeLike '*could not be removed*esxcli network ip interface remove -p vcf-test-*'
    }
    It 'makes nothing when <What>' -TestCases @(
        @{ What = 'the address is in use'; Set = { $World.InUse = @($T) }; Message = '*already answers a ping*' }
        @{ What = 'the host has vSAN'; Set = { New-World }; Message = '*already has a vmkernel port for vSAN*' }
        @{ What = 'the management port is on a distributed switch'; Set = { $World.Nodes['192.0.2.201'].Dvs = 'vds01' }; Message = '*not on a standard switch*' }
        @{ What = 'an old port is still there'; Set = { $World.Nodes['192.0.2.201'].Switches[0].Groups['vcf-test-abc123'] = 5 }; Message = '*still has the temporary port vcf-test-abc123*' }
        @{ What = 'the network card is in use'; Nic = 'vmnic0'; Set = { }; Message = '*in use by vSwitch0*' }
        @{ What = 'a distributed switch uses the network card'; Nic = 'vmnic2'; Set = { $World.Nodes['192.0.2.201'].Dvs = "vds01`n   Uplinks: vmnic1, vmnic2`n" }; Message = '*in use by a distributed switch*' }
        @{ What = 'the network card has no link'; Nic = 'vmnic3'; Set = { }; Message = '*has no link*' }
        @{ What = 'the host is offline'; Set = { $World.Offline = @('192.0.2.201') }; Message = '*could not be reached*' }) {
        param($What, $Nic, $Set, $Message)
        New-EarlyWorld
        . $Set
        $more = if ($Nic) { @{ TemporaryVsanNic = $Nic } } else { @{} }
        { Invoke-PortTest ($Temp + $more) } | Should -Throw $Message
        $World.Commands -match $Change | Should -BeNullOrEmpty
    }
    It 'uses a temporary switch with another network card' {
        New-EarlyWorld
        $r = Invoke-PortTest ($Temp + @{ TemporaryVsanNic = 'vmnic2' })
        (Get-Test $r $A $T TCP 2233).Result | Should -Be 'Open'
        $World.Commands -match 'standard uplink add -u vmnic2 -v vcf-test-' | Should -Not -BeNullOrEmpty
        Test-Clean | Should -BeTrue
    }
    It 'refuses wrong input: <Name> <Value>' -TestCases @(@{ Name = 'TemporaryVsanAddress'; Value = '198.51.100.74' }, @{ Name = 'TemporaryVsanAddress'; Value = '198.51.100.64/26' }, @{ Name = 'TemporaryVsanGateway'; Value = '198.51.100.1' }, @{ Name = 'TemporaryVsanHost'; Value = '' }, @{ Name = 'TemporaryVsanNic'; Value = 'vmnic2; reboot' }) {
        param($Name, $Value)
        New-EarlyWorld
        $all = $Temp.Clone(); $all[$Name] = $Value
        { Invoke-PortTest $all } | Should -Throw
        $World.Commands.Count | Should -Be 0
    }
}

Describe 'Scope' {
    It 'leaves out hosts in one subnet, unless you ask for them' {
        New-World
        $World.Nodes['192.0.2.102'] = New-Node 'esx-02a' @(@{ Vmk = 'vmk2'; Ip = '198.51.100.12'; Mask = '255.255.255.192'; Types = @('vsan'); Mtu = 9000 })
        $hosts = '192.0.2.101', '192.0.2.102'
        $r = Invoke-PortTest @{ PlanOnly = $true; EsxHost = $hosts }
        Get-Test $r $A '198.51.100.12' TCP 2233 | Should -BeNullOrEmpty
        $r = Invoke-PortTest @{ PlanOnly = $true; EsxHost = $hosts; WitnessHost = ''; IncludeSameSubnet = $true }
        Get-Test $r $A '198.51.100.12' TCP 2233 | Should -Not -BeNullOrEmpty
        $r.Tests.To.Address | Should -Not -Contain $W
        $r.Warnings | Should -BeLike '*no address of the witness*'
    }
}

Describe 'Without a workbook' {
    BeforeAll { $Bare = @{ WorkbookPath = $null; EsxHost = '192.0.2.101', '192.0.2.201' } }
    It 'tests the same as with a workbook' {
        New-World
        $key = { "$($_.From.Address)>$($_.To.Address) $($_.Protocol) $($_.Port) $($_.RuleStatus)" }
        $with = Invoke-PortTest @{ PlanOnly = $true }
        $without = Invoke-PortTest ($Bare + @{ PlanOnly = $true; WitnessHost = '203.0.113.200' })
        @($without.Tests | ForEach-Object $key | Sort-Object) | Should -Be @($with.Tests | ForEach-Object $key | Sort-Object)
        $without.Warnings | Should -BeNullOrEmpty
    }
    It 'finds a blocked port and writes the report' {
        New-World
        $World.Blocked = @("$W>$MA TCP 2233")
        $r = Invoke-PortTest ($Bare + @{ WitnessHost = '203.0.113.200' })
        @($r.Tests | Where-Object Result -EQ 'Blocked').Count | Should -Be 1
        (Get-Test $r $W $MA TCP 2233).Result | Should -Be 'Blocked'
        Split-Path $r.File -Leaf | Should -BeLike 'vsan-firewall-test-*.xlsx'
        Test-Path $r.File | Should -BeTrue
    }
    It 'has no witness unless you give one' {
        New-World
        $r = Invoke-PortTest ($Bare + @{ PlanOnly = $true })
        $r.Hosts.Count | Should -Be 2
        $r.Tests.Count | Should -Be 22
        $r.Warnings | Should -BeNullOrEmpty
    }
    It 'uses your own corrections' {
        New-World
        $rule = (Get-Content (Join-Path (Split-Path $PSScriptRoot -Parent) 'firewall/vcf-9.1-firewall-rules.json') -Raw | ConvertFrom-Json).rules | Where-Object { $_.source -eq 'ESX vSAN IP addresses' -and $_.destination -eq $_.source -and $_.ports -contains '1564' }
        $file = Join-Path $TestDrive 'custom.json'
        @{ corrections = @(@{ id = $rule.id; exclude = $true }) } | ConvertTo-Json -Depth 5 | Set-Content $file
        $r = Invoke-PortTest ($Bare + @{ PlanOnly = $true; CustomRulesPath = $file })
        $r.Tests.Count | Should -Be 20
        $r.Tests.Port | Should -Not -Contain 1564
    }
    It 'asks for the hosts' {
        New-World
        { Invoke-PortTest @{ WorkbookPath = $null } } | Should -Throw '*-EsxHost*'
    }
}

Describe 'On screen' {
    BeforeAll {
        # In a folder without workbooks, with prepared answers. The colors are in the message data of Write-Host.
        $Empty = Join-Path $TestDrive 'empty'; [void](New-Item -ItemType Directory -Path $Empty)
        function Invoke-Screen([string[]]$Answers, [hashtable]$Parameters = @{}) {
            $queue = New-Object System.Collections.Generic.Queue[string]
            foreach ($a in $Answers) { $queue.Enqueue($a) }
            Mock Start-Sleep { }
            Mock Read-Host { if (-not $queue.Count) { throw "Unexpected question: $Prompt" }; $queue.Dequeue() }
            Push-Location $Empty
            try { $out = & $ScriptFile -Credential $Account -OutputFolder (Join-Path $TestDrive 'out') -CustomRulesPath '' @Parameters 6>&1 } finally { Pop-Location }
            $queue.Count | Should -Be 0 -Because 'every answer should be used'
            $lines = @($out | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { $_.MessageData })
            [pscustomobject]@{ Result = $out | Where-Object { $_.PSObject.Properties['Tests'] }; Lines = $lines; Text = (@($lines | ForEach-Object { "$($_.Message)$(if (-not $_.NoNewLine) { "`n" })" }) -join '') }
        }
        function Get-Color($Screen, [string]$Like) { @($Screen.Lines | Where-Object { $_.Message -like $Like })[0].ForegroundColor }
    }
    It 'explains the test and asks for the hosts' {
        New-World
        $s = Invoke-Screen '', '192.0.2.101', '', '192.0.2.101, 192.0.2.201', '203.0.113.200', '', '', 'y'
        $s.Text | Should -BeLike '*Tests whether the firewall*You need*needs two hosts, or one host and the witness*'
        $s.Text | Should -BeLike "*Test-VcfFirewallPorts.ps1 *-EsxHost '192.0.2.101', '192.0.2.201' -WitnessHost '203.0.113.200'*"
        $s.Text | Should -Not -BeLike '*Credential*'
        $s.Result.Hosts.Count | Should -Be 3
        Get-Color $s '*All OK*' | Should -Be 'Green'
    }
    It 'asks for the workbook and shows a command line that gives the same test' {
        New-World
        $s = Invoke-Screen 'y', $Workbook, '', '', '', '', 'n'
        $s.Result.File | Should -BeNullOrEmpty
        $s.Text -match '(?m)^  (\.\\Test-VcfFirewallPorts\.ps1 .*)$' | Should -BeTrue
        $s.Result.Tests.Count | Should -Be (Invoke-PortTest @{ PlanOnly = $true }).Tests.Count
        $Matches[1] | Should -BeLike "*-WorkbookPath '*workbook.xlsx'*"
        $s.Text | Should -BeLike '*Nothing is sent*'
    }
    It 'asks for a temporary vSAN port and names the change before you agree' {
        New-World
        $n = $World.Nodes['192.0.2.201']; $n.Ports = @($n.Ports[0]); $n.Ports[0].Types = @(); $n.ClosedSets = @('rdt')
        $s = Invoke-Screen '', '192.0.2.101', '203.0.113.200', '', '192.0.2.201', '198.51.100.74/26', '198.51.100.65', '1612', '', 'y'
        $s.Text | Should -BeLike "*-TemporaryVsanHost '192.0.2.201' -TemporaryVsanAddress '198.51.100.74/26' -TemporaryVsanGateway '198.51.100.65' -TemporaryVsanVlan '1612'*"
        $s.Text | Should -BeLike '*changes esx-01b.example.com for a moment*vmk1 with 198.51.100.74*VLAN 1612*does not let vSAN traffic out yet*temporary port on esx-01b.example.com is removed*'
        @($n.Ports).Count | Should -Be 1
    }
    It 'shows red when something is blocked' {
        New-World
        $World.Blocked = @("$W>$MA TCP 2233")
        $s = Invoke-Screen 'y' @{ EsxHost = '192.0.2.101', '192.0.2.201'; WitnessHost = '203.0.113.200' }
        $s.Text | Should -Not -BeLike '*You need*'
        Get-Color $s '*BLOCKED*' | Should -Be 'Red'
        $s.Text | Should -BeLike '*witness (203.0.113.200) -> esx-01a (192.0.2.101)*Blocked  TCP 2233*1 of * tests are blocked*'
        Get-Color $s '*OPEN*' | Should -Be 'Green'
        $s.Text | Should -Not -BeLike '*All OK*'
    }
    It 'is not green when <What>' -TestCases @(@{ What = 'a test cannot tell'; Text = '*need a look*' }, @{ What = 'a host is offline'; Text = '*not everything could be tested*' }) {
        param($What, $Text)
        New-World
        $hosts = '192.0.2.101', '192.0.2.201'
        if ($What -like '*offline') { $World.Offline = @('192.0.2.201') } else { $World.WrongPort = @($MB); $World.Blocked = @("$MB>$W TCP 2233") }
        $s = Invoke-Screen 'y' @{ EsxHost = $hosts; WitnessHost = '203.0.113.200' }
        Get-Color $s $Text | Should -Be 'Yellow'
        $s.Text | Should -Not -BeLike '*All OK*'
    }
}
