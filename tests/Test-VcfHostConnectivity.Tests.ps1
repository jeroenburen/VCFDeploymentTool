#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Runs the script against simulated ESX hosts. New-SSHSession is replaced. All names and addresses are fictional.

BeforeAll {
    . (Join-Path $PSScriptRoot 'TestWorkbook.ps1')
    $ScriptFile = Join-Path (Split-Path $PSScriptRoot -Parent) 'Test-VcfHostConnectivity.ps1'
    $NameValues = @{
        mgmt_domain_deployment_type_chosen = 'VMware Cloud Foundation'; vcf_granular_option_chosen = 'Deploy a new VCF fleet'; input_mgmt_sddc_domain = 'test-m01'
        mgmt_stretched_cluster_result = 'Included'; wld_domain_result = 'Excluded'; mgmt_principal_storage_chosen = 'vSAN-ESA'
        input_mgmt_az1_host1_mgmt_ip = '192.0.2.101'; input_mgmt_az2_host1_mgmt_ip = '192.0.2.201'; input_mgmt_witness_ip = '203.0.113.200'
        input_region_dns1_ip = '192.0.2.4'; input_region_dns2_ip = '192.0.2.5'
        mgmt_domain_vcf_operations_ha_mode_chosen = 'Simple (Single node)'
        input_mgmt_vc_fqdn = 'vc01.example.com'; input_mgmt_vc_ip = '192.0.2.10'
        input_mgmt_nsxt_vip_fqdn = 'nsx01.example.com'; input_mgmt_nsxt_vip_ip = '192.0.2.20'; input_mgmt_nsxt_mgra_fqdn = 'nsx01a.example.com'
        input_xreg_vrops_nodea_fqdn = 'ops01a.example.com'
    }

    function New-World {
        # The network. Tests change it before the run.
        $Global:World = @{
            Hosts    = @{ '192.0.2.101' = 'esx-01a'; '192.0.2.201' = 'esx-01b'; '203.0.113.200' = 'witness' }
            Records  = @{ 'vc01.example.com' = '192.0.2.10'; 'nsx01.example.com' = '192.0.2.20'; 'nsx01a.example.com' = '192.0.2.21'; 'ops01a.example.com' = '192.0.2.30' }
            NoPtr    = @()        # addresses without a PTR record
            Servers  = '192.0.2.4, 192.0.2.5'
            Down     = @()        # DNS servers that do not answer
            Broken   = @()        # DNS servers that answer with SERVFAIL
            Ping     = '3 packets transmitted, 3 packets received, 0% packet loss round-trip min/avg/max = 0.201/0.262/0.330 ms'
            Style    = 'esx'      # or bind or busybox: the format of nslookup
            NoClientDns = $false  # the computer that runs the script finds nothing
            Offline  = @(); Garbled = @()
            Commands = New-Object System.Collections.Generic.List[string]
            Closed   = 0
        }
    }
    function Global:Get-SimLookup([string]$Query, [string]$Server) {
        $w = $Global:World
        if ($w.Down -contains $Server) { return ";; communications error to $Server#53: timed out ;; no servers could be reached" }
        if ($w.Broken -contains $Server) { return "Server: $Server Address: $Server#53 ** server can't find ${Query}: SERVFAIL" }
        $reverse = $Query -match '^[\d.]+$'
        $answer = if ($reverse) { $w.Records.Keys | Where-Object { $w.Records[$_] -eq $Query -and $w.NoPtr -notcontains $Query } | Select-Object -First 1 } else { $w.Records[$Query] }
        if ($w.Style -eq 'busybox') {
            if (-not $answer) { return "Server: $Server Address 1: $Server dns.example.com nslookup: can't resolve '$Query'" }
            if ($reverse) { return "Server: $Server Address 1: $Server dns.example.com Name: $Query Address 1: $Query $answer" }
            return "Server: $Server Address 1: $Server dns.example.com Name: $Query Address 1: $answer $Query"
        }
        # esx: the format of a real ESX host, with the port of the DNS server after a colon
        $port = if ($w.Style -eq 'esx') { ':53' } else { '#53' }
        $arpa = if ($reverse) { $p = $Query.Split('.'); "$($p[3]).$($p[2]).$($p[1]).$($p[0]).in-addr.arpa" }
        if (-not $answer) { return "Server: $Server Address: $Server$port ** server can't find $(if ($reverse) { $arpa } else { $Query }): NXDOMAIN" }
        if ($reverse) { return $(if ($w.Style -eq 'esx') { "Server: $Server Address: $Server$port $arpa name = $answer" } else { "$arpa name = $answer." }) }
        return "Server: $Server Address: $Server$port Name: $Query Address: $answer"
    }
    function Global:Get-LocalAnswer([string]$Query) { if ($Global:World.NoClientDns) { "can't resolve $Query" } else { Get-SimLookup $Query 'client' } }
    function Global:Get-SimOutput([string]$Address, [string]$Command) {
        $w = $Global:World
        foreach ($g in $w.Garbled) { if ($Command -like $g) { return '' } }
        switch -Regex ($Command) {
            '^esxcli system hostname get$' { return "   Domain Name: example.com`n   Fully Qualified Domain Name: $($w.Hosts[$Address]).example.com`n   Host Name: $($w.Hosts[$Address])`n" }
            '^esxcli network ip dns server list$' { return "   DNSServers: $($w.Servers)`n" }
            '^set -f; \(r=\$\(nslookup' { return (@(foreach ($m in [regex]::Matches($Command, 'nslookup (\S+) (\S+) 2>&1')) { "@@ $($m.Groups[1].Value) $(Get-SimLookup $m.Groups[1].Value $m.Groups[2].Value)" }) -join "`n") }
            '^vmkping -c 3 -W 2 (\S+) 2>&1$' { return "PING $($Matches[1]) ($($Matches[1])): 56 data bytes`n`n--- $($Matches[1]) ping statistics ---`n$($w.Ping)`n" }
        }
        throw "The simulation does not know: $Command"
    }
    function Global:New-SSHSession($ComputerName, $Credential, $ConnectionTimeout, [switch]$AcceptKey) {
        if ($Global:World.Offline -contains $ComputerName) { throw 'Connection failed to establish within 15000 milliseconds.' }
        $client = [pscustomobject]@{ Address = $ComputerName }
        $client | Add-Member ScriptMethod CreateCommand {
            param($text)
            $Global:World.Commands.Add($text)
            $command = [pscustomobject]@{ Address = $this.Address; Text = $text; CommandTimeout = $null }
            $command | Add-Member ScriptMethod BeginExecute { 'waiting' }
            $command | Add-Member ScriptMethod EndExecute { param($wait) Get-SimOutput $this.Address $this.Text }
            $command | Add-Member ScriptMethod Dispose { }
            return $command
        }
        return [pscustomobject]@{ Host = $ComputerName; Session = $client }
    }
    function Global:Remove-SSHSession($SSHSession) { $Global:World.Closed++; $true }

    function New-Workbook([string]$Name, [hashtable]$Changes = @{}) {
        $path = Join-Path $TestDrive $Name; $values = $NameValues.Clone()
        foreach ($key in $Changes.Keys) { $values[$key] = $Changes[$key] }
        $cells = @{}; $defined = @{}; $row = 0
        foreach ($key in $values.Keys) { $row++; $cells["C$row"] = $values[$key]; $defined[$key] = "'Values'!`$C`$$row" }
        Write-TestWorkbook -Path $path -Sheets ([ordered]@{ Values = $cells }) -Names $defined
        return $path
    }
    $Workbook = New-Workbook 'workbook.xlsx'
    $Account = New-Object pscredential('root', (ConvertTo-SecureString 'x' -AsPlainText -Force))
    $Bare = @{ EsxHost = '192.0.2.101', '192.0.2.201'; VCenter = 'vc01.example.com'; DnsName = 'nsx01.example.com', 'ops01a.example.com' }

    function Invoke-Test([hashtable]$Parameters = $Bare) {
        Mock Start-Sleep { }
        & $ScriptFile -Credential $Account -Force -OutputFolder (Join-Path $TestDrive 'out') @Parameters 6>$null
    }
    function Get-Test($Result, [string]$Type, [string]$Query, [string]$Server = '*') { @($Result.Tests | Where-Object { $_.Type -eq $Type -and $_.Query -eq $Query -and $_.Server -like $Server }) }
}
AfterAll {
    Remove-Item Function:\New-SSHSession, Function:\Remove-SSHSession, Function:\Get-SimOutput, Function:\Get-SimLookup, Function:\Get-LocalAnswer -ErrorAction SilentlyContinue
    Remove-Variable World -Scope Global -ErrorAction SilentlyContinue
}

Describe 'With a workbook' {
    It 'takes the hosts, the names and the planned addresses from the workbook' {
        New-World
        $r = Invoke-Test @{ WorkbookPath = $Workbook }
        @($r.Hosts | ForEach-Object Address) | Should -Be '192.0.2.101', '192.0.2.201', '203.0.113.200'
        @($r.Tests | Where-Object Type -EQ 'DNS' | ForEach-Object Role | Sort-Object -Unique) | Should -Be 'NSX Manager A', 'NSX Manager VIP', 'vCenter', 'VCF Operations node A'
        @($r.Tests | Where-Object Result -NE 'OK') | Should -BeNullOrEmpty
        # 3 hosts: 4 names on 2 servers in both directions, and a ping. This computer: 4 names in both directions.
        $r.Tests.Count | Should -Be (3 * (4 * 2 * 2 + 1) + 4 * 2)
        (Get-Test $r 'DNS' 'vc01.example.com')[0].Evidence | Should -BeLike '192.0.2.10, as in the workbook*'
        # The other nodes are empty, which is right for a deployment with one node
        $r.Warnings | Should -BeNullOrEmpty
        Test-Path $r.File | Should -BeTrue
        $World.Closed | Should -Be 3
    }
    It 'reports an address and DNS servers that are not the planned ones' {
        New-World
        $World.Records['vc01.example.com'] = '192.0.2.99'; $World.Servers = '192.0.2.4'
        $r = Invoke-Test @{ WorkbookPath = $Workbook; WitnessHost = '' }
        $t = (Get-Test $r 'DNS' 'vc01.example.com')[0]
        $t.Result | Should -Be 'Check'; $t.Evidence | Should -BeLike '*192.0.2.99*workbook has 192.0.2.10*'
        # The host pings what DNS gives
        Get-Test $r 'Ping' '192.0.2.99' | Should -HaveCount 2
        $r.Warnings -match 'uses the DNS servers 192.0.2.4, but the workbook has 192.0.2.4, 192.0.2.5' | Should -HaveCount 2
    }
    It 'warns about a name that should be in the workbook' {
        New-World
        $r = Invoke-Test @{ WorkbookPath = New-Workbook 'ha.xlsx' @{ mgmt_domain_vcf_operations_ha_mode_chosen = 'High Availability (Three nodes)'; input_mgmt_nsxt_mgra_fqdn = '' } }
        $r.Warnings -match 'no name for NSX Manager [ABC]' | Should -HaveCount 3
        $r.Warnings -match 'no name for VCF Operations (VIP|node [BC])' | Should -HaveCount 3
    }
    It 'uses vCenter and NSX of the chosen domain' {
        New-World
        $World.Records['vc02.example.com'] = '192.0.2.40'
        $book = New-Workbook 'wld.xlsx' @{ wld_domain_result = 'Included'; input_wld_vc_fqdn = 'vc02.example.com'; input_wld_vc_ip = '192.0.2.40'; input_wld_az1_host1_mgmt_ip = '192.0.2.101' }
        $r = Invoke-Test @{ WorkbookPath = $book; Domain = 'Wld' }
        @($r.Hosts | ForEach-Object Address) | Should -Be '192.0.2.101'
        @($r.Tests | Where-Object Type -EQ 'DNS' | ForEach-Object Query | Sort-Object -Unique) | Should -Be 'ops01a.example.com', 'vc02.example.com'
        Get-Test $r 'Ping' '192.0.2.40' | Should -HaveCount 1
    }
    It 'pings the planned address when DNS does not work' {
        New-World
        $World.Down = '192.0.2.4', '192.0.2.5'
        $r = Invoke-Test @{ WorkbookPath = $Workbook }
        (Get-Test $r 'Ping' '192.0.2.10').Result | Should -Be 'OK', 'OK', 'OK'
    }
}

Describe 'Results' {
    It 'is OK with the output of <Style>' -TestCases @(@{ Style = 'esx' }, @{ Style = 'bind' }, @{ Style = 'busybox' }) {
        param($Style)
        New-World; $World.Style = $Style
        $r = Invoke-Test
        $r.Tests.Count | Should -Be (2 * (3 * 2 * 2 + 1) + 3 * 2)
        @($r.Tests | Where-Object Result -NE 'OK') | Should -BeNullOrEmpty
        (Get-Test $r 'DNS' 'nsx01.example.com')[0].Evidence | Should -Be '192.0.2.20.'
        (Get-Test $r 'Reverse DNS' '192.0.2.20')[0].Evidence | Should -Be 'nsx01.example.com.'
        (Get-Test $r 'Ping' '192.0.2.10')[0].Evidence | Should -BeLike '3 of 3*0.262 ms*'
    }
    It 'fails on a name or address that is not in DNS (<Style>)' -TestCases @(@{ Style = 'esx' }, @{ Style = 'bind' }, @{ Style = 'busybox' }) {
        param($Style)
        New-World; $World.Style = $Style
        $World.Records.Remove('nsx01.example.com'); $World.NoPtr = @('192.0.2.30')
        $r = Invoke-Test
        (Get-Test $r 'DNS' 'nsx01.example.com').Result | Select-Object -Unique | Should -Be 'Failed'
        $ptr = (Get-Test $r 'Reverse DNS' '192.0.2.30')[0]
        $ptr.Result | Should -Be 'Failed'; $ptr.Evidence | Should -BeLike '*PTR*'
        (Get-Test $r 'DNS' 'ops01a.example.com').Result | Select-Object -Unique | Should -Be 'OK'
    }
    It 'finds the one DNS server that does not work' {
        New-World
        $World.Down = @('192.0.2.5')
        $r = Invoke-Test
        (Get-Test $r 'DNS' 'vc01.example.com' '192.0.2.4').Result | Select-Object -Unique | Should -Be 'OK'
        $bad = (Get-Test $r 'DNS' 'vc01.example.com' '192.0.2.5')[0]
        $bad.Result | Should -Be 'Failed'; $bad.Evidence | Should -BeLike '*does not answer*'
        (Get-Test $r 'Ping' '192.0.2.10').Result | Should -Be 'OK', 'OK'
        New-World; $World.Broken = @('192.0.2.5')
        (Get-Test (Invoke-Test) 'DNS' 'vc01.example.com' '192.0.2.5')[0].Evidence | Should -BeLike '*SERVFAIL*'
    }
    It 'also looks up the names from this computer' {
        New-World; $World.NoClientDns = $true
        $r = Invoke-Test
        $mine = @($r.Tests | Where-Object { $_.Node.Name -eq 'This computer' })
        $mine.Query | Should -Be 'ops01a.example.com', 'nsx01.example.com', 'vc01.example.com' -Because 'there is no address to look up'
        $mine.Result | Select-Object -Unique | Should -Be 'Failed'
        @($r.Tests | Where-Object { $_.Node.Name -ne 'This computer' -and $_.Result -ne 'OK' }) | Should -BeNullOrEmpty
        $r.Warnings | Should -BeNullOrEmpty
    }
    It 'wants the same name back for an address' {
        New-World
        $World.Records['ops01a.example.com'] = '192.0.2.10'; $World.Records.Remove('vc01.example.com'); $World.Records['old.example.com'] = '192.0.2.20'; $World.Records.Remove('nsx01.example.com')
        $r = Invoke-Test @{ EsxHost = '192.0.2.101'; DnsName = 'ops01a.example.com' }
        (Get-Test $r 'Reverse DNS' '192.0.2.10')[0].Result | Should -Be 'OK'
        $World.Records = @{ 'a.example.com' = '192.0.2.10' }
        Mock -CommandName Get-SimLookup -MockWith { if ($Query -match '^\d') { '10.2.0.192.in-addr.arpa name = other.example.com.' } else { "Server: x Address: 192.0.2.4#53 Name: $Query Address: 192.0.2.10" } }
        $t = (Get-Test (Invoke-Test @{ EsxHost = '192.0.2.101'; DnsName = 'a.example.com' }) 'Reverse DNS' '192.0.2.10')[0]
        $t.Result | Should -Be 'Check'; $t.Evidence | Should -BeLike '*other.example.com, not a.example.com*'
    }
    It 'judges a ping with "<Ping>" as <Expected>' -TestCases @(
        @{ Ping = '3 packets transmitted, 0 packets received, 100% packet loss'; Expected = 'Failed' }
        @{ Ping = '3 packets transmitted, 2 packets received, 33.3333% packet loss'; Expected = 'Check' }
        @{ Ping = 'sendto() failed (Host is down)'; Expected = 'Failed' }
        @{ Ping = ''; Expected = 'Unknown' }
    ) {
        param($Ping, $Expected)
        New-World; $World.Ping = $Ping
        (Get-Test (Invoke-Test) 'Ping' '192.0.2.10').Result | Should -Be $Expected, $Expected
    }
    It 'gives Unknown, not Failed, when a command gives no output' {
        New-World; $World.Garbled = @('*nslookup*')
        $r = Invoke-Test
        ($r.Tests | Where-Object { $_.Type -eq 'DNS' -and $_.Node.Name -ne 'This computer' }).Result | Select-Object -Unique | Should -Be 'Unknown'
        ($r.Tests | Where-Object Type -EQ 'Ping').Evidence | Should -BeLike '*no address to ping*'
        New-World; $World.Garbled = @('*dns server list')
        ((Invoke-Test).Tests | Where-Object { $_.Type -eq 'DNS' -and $_.Node.Name -ne 'This computer' }).Evidence | Should -BeLike '*could not be read*'
        New-World; $World.Servers = ''
        ((Invoke-Test).Tests | Where-Object { $_.Type -eq 'DNS' -and $_.Node.Name -ne 'This computer' }).Evidence | Should -BeLike '*has no DNS server*'
    }
}

Describe 'Safety' {
    It 'only reads, looks up and pings' {
        New-World
        [void](Invoke-Test)
        $World.Commands | Where-Object { $_ -notmatch '^(esxcli [\w ]+ (get|list)|set -f; (\(r=\$\(nslookup [\w.-]+ [\d.]+ 2>&1\); echo "@@ [\w.-]+" \$r\) & )+wait|vmkping -c 3 -W 2 [\d.]+ 2>&1)$' } | Should -BeNullOrEmpty
    }
    It 'never sends a name with other characters to a host' {
        New-World
        $r = Invoke-Test @{ EsxHost = '192.0.2.101'; VCenter = 'vc01.example.com'; DnsName = 'a;reboot', '$(reboot)', '-x', "a`nreboot" }
        $World.Commands -match 'reboot| -x' | Should -BeNullOrEmpty
        $r.Warnings -match 'not a valid host name' | Should -HaveCount 4
    }
    It 'goes on without a host that is offline' {
        New-World; $World.Offline = @('192.0.2.201')
        $r = Invoke-Test
        $r.Warnings | Should -BeLike '*192.0.2.201: No SSH connection*'
        Get-Test $r 'Ping' '192.0.2.10' | Should -HaveCount 1
        $World.Closed | Should -Be 1
    }
    It 'only pings when vCenter is an address, and needs something to test' {
        New-World
        $r = Invoke-Test @{ EsxHost = '192.0.2.101'; VCenter = '192.0.2.10' }
        $r.Tests.Type | Should -Be 'Ping'
        { Invoke-Test @{ EsxHost = '192.0.2.101' } } | Should -Throw '*nothing to test*'
        { Invoke-Test @{} } | Should -Throw '*-EsxHost*'
    }
}

Describe 'On screen' {
    BeforeAll {
        $Empty = Join-Path $TestDrive 'empty'; [void](New-Item -ItemType Directory -Path $Empty)
        function Invoke-Screen([string[]]$Answers) {
            $queue = New-Object System.Collections.Generic.Queue[string]
            foreach ($a in $Answers) { $queue.Enqueue($a) }
            Mock Start-Sleep { }
            Mock Read-Host { if (-not $queue.Count) { throw "Unexpected question: $Prompt" }; $queue.Dequeue() }
            Push-Location $Empty
            try { $out = & $ScriptFile -Credential $Account -OutputFolder (Join-Path $TestDrive 'out') 6>&1 } finally { Pop-Location }
            $queue.Count | Should -Be 0 -Because 'every answer should be used'
            $lines = @($out | Where-Object { $_ -is [System.Management.Automation.InformationRecord] } | ForEach-Object { $_.MessageData })
            [pscustomobject]@{ Lines = $lines; Text = (@($lines | ForEach-Object { "$($_.Message)$(if (-not $_.NoNewLine) { "`n" })" }) -join '') }
        }
        function Get-Color($Screen, [string]$Like) { @($Screen.Lines | Where-Object { $_.Message -like $Like })[0].ForegroundColor }
    }
    It 'asks for the hosts and names, and is green when all is well' {
        New-World
        $s = Invoke-Screen '', '', '192.0.2.101, 192.0.2.201', 'vc01.example.com', 'nsx01.example.com ops01a.example.com'
        $s.Text | Should -BeLike "*.\Test-VcfHostConnectivity.ps1 -OutputFolder * -EsxHost '192.0.2.101', '192.0.2.201' -VCenter 'vc01.example.com' -DnsName 'nsx01.example.com', 'ops01a.example.com'*"
        $s.Text | Should -Not -BeLike '*Credential*'
        Get-Color $s '*All OK*' | Should -Be 'Green'
    }
    It 'shows a problem of all hosts once, in red' {
        New-World; $World.Records.Remove('nsx01.example.com'); $World.Servers = '192.0.2.4'
        $s = Invoke-Screen '', '192.0.2.101, 192.0.2.201', 'vc01.example.com', 'nsx01.example.com'
        [regex]::Matches($s.Text, 'DNS Other nsx01.example.com on DNS server 192.0.2.4, from all 2 hosts').Count | Should -Be 1
        Get-Color $s '*tests failed*' | Should -Be 'Red'
        $s.Text | Should -Not -BeLike '*All OK*'
    }
    It 'asks for the workbook' {
        New-World
        (Invoke-Screen 'y', $Workbook, '', '').Text | Should -BeLike "*-WorkbookPath '*workbook.xlsx'*All OK*"
    }
}
