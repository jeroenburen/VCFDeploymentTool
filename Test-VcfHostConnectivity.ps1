<#
.SYNOPSIS
    Tests from every ESX host whether it can ping vCenter and find vCenter, NSX Manager and VCF Operations in DNS.

.DESCRIPTION
    Does the tests VCF_007 (ping) and VCF_008 (DNS) of Broadcom's verification workbook, and some more. Logs in to the
    ESX hosts with SSH and runs these tests on each host:

      DNS          Looks up every name on every DNS server that the host uses. Each server is a separate test, because
                   the host hides a broken server when the other one works.
      Reverse DNS  Looks up the address and checks that it gives the same name. VCF needs both.
      Ping         Pings vCenter three times, on the address that the host found in DNS.

    The computer where you run the script does the DNS and Reverse DNS tests too, with its own DNS settings. That is what
    VCF_008 asks: a lookup from a client.

    With a Planning and Preparation Workbook the hosts, names and addresses come from the workbook. The script then also
    checks whether DNS gives the planned address and whether the hosts use the planned DNS servers. Without a workbook you
    give the hosts and names with -EsxHost, -VCenter and -DnsName. Started without a workbook and hosts, the script asks.

    Result:

      OK       The test gives the expected answer.
      Failed   There is no answer, or DNS does not know the name or the address.
      Check    There is an answer, but not the expected one. Or a part of the pings is lost.
      Unknown  The test cannot tell. The evidence says why.

    The script changes nothing on the hosts. SSH has to be enabled on every host; the script does not do that.

    Needs the module Posh-SSH: Install-Module Posh-SSH -Scope CurrentUser
    Works in Windows PowerShell 5.1 and PowerShell 7.

.PARAMETER WorkbookPath
    The filled-in Planning and Preparation Workbook. Optional when you use -EsxHost.

.PARAMETER Domain
    The domain in the workbook whose hosts are tested: Mgmt (default) or Wld. The hosts look up vCenter and NSX of their
    own domain, and VCF Operations.

.PARAMETER EsxHost
    Management addresses of the ESX hosts, separated by commas. Default: the hosts of the domain in the workbook, in both availability zones.

.PARAMETER WitnessHost
    Management address of the vSAN witness, which is also an ESX host. Default: the witness in the workbook. Use '' to leave it out.

.PARAMETER VCenter
    Name of vCenter. Default: the name in the workbook. With an IP address there is only a ping, and no DNS test of vCenter.

.PARAMETER DnsName
    Other names to look up, such as NSX Manager and VCF Operations nodes. They are added to those of the workbook.

.PARAMETER Credential
    Account for SSH, usually root. The script asks for it when it is left out, and asks again for a host that refuses it.

.PARAMETER WitnessCredential
    Account for the witness. Default: the same as for the hosts.

.PARAMETER Force
    Does not ask for another password or for missing input.

.PARAMETER AcceptHostKey
    Accepts the SSH key of a host that Posh-SSH does not know yet. Without it Posh-SSH asks for every new host.

.PARAMETER OutputFolder
    Folder for the report and the log. Default: .\vcf-specs. Every run writes new files. The log has the commands and the
    output of the hosts. It has no passwords.

.EXAMPLE
    .\Test-VcfHostConnectivity.ps1

    Explains the test and asks for the input.

.EXAMPLE
    .\Test-VcfHostConnectivity.ps1 -WorkbookPath .\pnp.xlsx

.EXAMPLE
    .\Test-VcfHostConnectivity.ps1 -EsxHost 192.0.2.11, 192.0.2.12 -VCenter vc01.example.com -DnsName nsx01.example.com, ops01.example.com

    Without a workbook.

.NOTES
    Version 1.1

    1.1  Also looks up the names from the computer where the script runs.
    1.0  First version.
#>
[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [ValidateSet('Mgmt', 'Wld')][string]$Domain = 'Mgmt',
    [string[]]$EsxHost,
    [string]$WitnessHost,
    [string]$VCenter,
    [string[]]$DnsName,
    [System.Management.Automation.PSCredential]$Credential,
    [System.Management.Automation.PSCredential]$WitnessCredential,
    [switch]$Force,
    [switch]$AcceptHostKey,
    [string]$OutputFolder = (Join-Path (Get-Location) 'vcf-specs')
)

$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.1'
foreach ($name in 'Read-Path.ps1', 'Read-Answer.ps1', 'Write-Xlsx.ps1', 'Esx-Ssh.ps1') { . (Join-Path (Join-Path $PSScriptRoot 'lib') $name) }

#region ---------- Tests ----------
function New-Test($EsxNode, [string]$Type, $Target, [string]$Query, [string]$Server) {
    [pscustomobject]@{ Node = $EsxNode; Type = $Type; Role = $Target.Role; Query = $Query; Server = $Server; Expected = ''; Answer = ''; Result = ''; Evidence = '' }
}
function Set-Result($Test, [string]$Result, [string]$Evidence) { $Test.Result = $Result; $Test.Evidence = $Evidence }

function Get-LookupCommand([string[]]$Queries, [string]$Server) {
    # All lookups on one DNS server at the same time. echo with `$r without quotes puts each answer on one line; set -f leaves * alone.
    $parts = foreach ($query in $Queries) { "(r=`$(nslookup $query $Server 2>&1); echo ""@@ $query"" `$r) &" }
    return "set -f; $($parts -join ' ') wait"
}
function Invoke-Lookup($Tests) {
    # Runs the lookups on all hosts at the same time, one DNS server per host after the other. Gives every test its Answer.
    $queues = @($Tests | Where-Object { $_.Server -and $_.Node -ne $local } | Group-Object { $_.Node.Address } | ForEach-Object { , @($_.Group | Group-Object Server) })
    for ($i = 0; $i -lt ($queues | ForEach-Object { $_.Count } | Measure-Object -Maximum).Maximum; $i++) {
        $jobs = @(foreach ($queue in $queues) {
                if ($i -ge $queue.Count) { continue }
                $mine = $queue[$i].Group
                [pscustomobject]@{ Tests = $mine; Job = Start-Remote $mine[0].Node (Get-LookupCommand @($mine.Query | Select-Object -Unique) $queue[$i].Name) 90 }
            })
        foreach ($job in $jobs) {
            $answers = @{}
            foreach ($line in ((Receive-Remote $job.Job) -split "`r?`n")) { if ($line -match '^@@ (\S+) ?(.*)$') { $answers[$Matches[1]] = $Matches[2].Trim() } }
            foreach ($t in $job.Tests) { $t.Answer = "$($answers[$t.Query])" }
        }
    }
}
if (-not (Get-Command Get-LocalAnswer -ErrorAction SilentlyContinue)) {   # the tests have their own
    function Get-LocalAnswer([string]$Query) {
        # Looks up a name or an address with the DNS settings of this computer. The answer looks like that of nslookup.
        # Not nslookup itself, because its output is translated on a computer that is not in English.
        try {
            if ($null -eq (ConvertTo-IPNumber $Query)) {
                $found = @([System.Net.Dns]::GetHostAddresses($Query) | Where-Object { $_.AddressFamily -eq 'InterNetwork' } | ForEach-Object { "Address: $($_.IPAddressToString)" })
                if ($found.Count) { return "Name: $Query $($found -join ' ')" }
            }
            else {
                $name = [System.Net.Dns]::GetHostEntry([System.Net.IPAddress]::Parse($Query)).HostName
                if ($name -and $name -ne $Query) { return "$Query.in-addr.arpa name = $name" }
            }
        }
        catch { Write-Verbose "$Query`: $($_.Exception.Message)" }
        return "can't resolve $Query"
    }
}
function Invoke-LocalLookup($Tests) {
    foreach ($t in $Tests) {
        $t.Answer = Get-LocalAnswer $t.Query
        $Script:Log.Add("=== $(Get-Date -Format 'HH:mm:ss') $($t.Node.Name), lookup of $($t.Query)"); $Script:Log.Add($t.Answer)
    }
}
function ConvertFrom-Lookup([string]$Text) {
    # Reads the answer of nslookup on one line. ESX versions differ: "Address: 192.0.2.1" or "Address 1: 192.0.2.1 name".
    # The part before "Name:" is about the DNS server itself.
    $ip = '\d{1,3}(?:\.\d{1,3}){3}'
    $body = if ($Text -match '\bName:\s*(.*)$') { $Matches[1] } else { '' }
    $addresses = @([regex]::Matches($body, "Address(?: \d+)?:\s*($ip)(?![\d.#])") | ForEach-Object { $_.Groups[1].Value } | Select-Object -Unique)
    $names = @([regex]::Matches($Text, '\.arpa\.?\s+name = (\S+)') | ForEach-Object { $_.Groups[1].Value })
    if (-not $names.Count) { $names = @([regex]::Matches($body, "Address \d+:\s*$ip\s+([A-Za-z0-9][\w.-]*)(?=\s|$)") | ForEach-Object { $_.Groups[1].Value } | Where-Object { $_ -ne 'Address' }) }
    $problem = switch -Regex ($Text) {
        'NXDOMAIN|No answer' { 'unknown'; break }
        "server can't find \S+ (\w+)" { "error $($Matches[1])"; break }
        'timed out|no servers could be reached|is down|unreachable|connection refused|no response' { 'silent'; break }
        "can't (find|resolve)" { 'none'; break }
    }
    return [pscustomobject]@{ Addresses = $addresses; Names = @($names | ForEach-Object { $_.TrimEnd('.') } | Select-Object -Unique); Problem = "$problem" }
}
function Set-LookupProblem($Test, [string]$Problem) {
    # The result of a lookup without a usable answer
    $what = if ($Test.Type -eq 'DNS') { 'this name' } else { 'this address (no PTR record)' }
    switch -Regex ($Problem) {
        '^unknown' { Set-Result $Test 'Failed' "The DNS server does not know $what."; break }
        '^error (.*)' { Set-Result $Test 'Failed' "The DNS server answers with the error $($Matches[1])."; break }
        '^silent' { Set-Result $Test 'Failed' 'The DNS server does not answer. Check the server, and the firewall for UDP and TCP 53.'; break }
        '^none' { Set-Result $Test 'Failed' "The lookup gives no answer: the server does not know $what or cannot be reached."; break }
        default { Set-Result $Test 'Unknown' "nslookup gave no usable output$(if ($Test.Answer) { ": $($Test.Answer)" }). See the log file." }
    }
}
function Resolve-Lookup($Test) {
    $t = $Test
    if (-not $t.Server) {
        if ($t.Node.DnsRead) { Set-Result $t 'Failed' 'The host has no DNS server.' } else { Set-Result $t 'Unknown' 'The DNS servers of the host could not be read. See the log file.' }
        return
    }
    $found = ConvertFrom-Lookup $t.Answer
    if ($t.Type -eq 'DNS') {
        if (-not $found.Addresses.Count) { Set-LookupProblem $t $found.Problem; return }
        $list = $found.Addresses -join ', '
        if ($t.Expected -and $found.Addresses -notcontains $t.Expected) { Set-Result $t 'Check' "DNS gives $list, but the workbook has $($t.Expected)." }
        else { Set-Result $t 'OK' "$list$(if ($t.Expected) { ', as in the workbook' })." }
        return
    }
    if (-not $found.Names.Count) { Set-LookupProblem $t $found.Problem; return }
    $list = $found.Names -join ', '
    $same = @($found.Names | Where-Object { $_ -eq $t.Expected -or ($t.Expected -notmatch '\.' -and $_.Split('.')[0] -eq $t.Expected) }).Count
    if ($same) { Set-Result $t 'OK' "$list." } else { Set-Result $t 'Check' "The address gives the name $list, not $($t.Expected)." }
}

function Resolve-Ping($Test) {
    $t = $Test
    if ($t.Answer -notmatch '(\d+) packets transmitted, (\d+) packets received') {
        if ($t.Answer -match 'sendto\(\) failed \(([^)]*)\)') { Set-Result $t 'Failed' "The host cannot send the ping: $($Matches[1])." }
        else { Set-Result $t 'Unknown' "vmkping gave no usable output$(if ($t.Answer) { ": $($t.Answer)" }). See the log file." }
        return
    }
    $sent = [int]$Matches[1]; $received = [int]$Matches[2]
    if (-not $received) {
        $why = if ($t.Answer -match 'sendto\(\) failed \(([^)]*)\)') { "The host cannot send the ping: $($Matches[1])." } else { 'No answer. vCenter is off, the route is wrong, or a firewall blocks ping.' }
        Set-Result $t 'Failed' $why
    }
    elseif ($received -lt $sent) { Set-Result $t 'Check' "Only $received of $sent pings are answered." }
    else { Set-Result $t 'OK' "$received of $sent pings are answered$(if ($t.Answer -match 'min/avg/max = [\d.]+/([\d.]+)/') { ", $($Matches[1]) ms on average" })." }
}
#endregion

#region ---------- Screen ----------
function Read-TestInput($Bound) {
    # Asks for what is not given as a parameter. Returns the parameters to add.
    $answers = [ordered]@{}
    $ask = { param($Explanation, $Question, $Default) Write-Host ''; foreach ($line in $Explanation) { Write-Host "  $line" -ForegroundColor Gray }; Read-Answer $Question $Default }
    $split = { param($Text) @("$Text" -split '[,\s]+' | Where-Object { $_ } | Select-Object -Unique) }

    $default = if (@(Get-ChildItem -Path . -Filter '*.xlsx' -File -ErrorAction SilentlyContinue).Count) { 'y' } else { 'n' }
    if ((& $ask @('A filled-in Planning and Preparation Workbook is optional. With it, the script finds the hosts and names', 'itself, and checks whether DNS gives the planned addresses.') 'Use a workbook? (y/n)' $default) -match '^y') {
        $answers.WorkbookPath = Read-Workbook
        if (-not $Bound.ContainsKey('Domain')) {
            do { $domain = & $ask 'Mgmt is the management domain, Wld the workload domain.' 'Domain: Mgmt or Wld' 'Mgmt' } until ($domain -in 'Mgmt', 'Wld')
            if ($domain -ne 'Mgmt') { $answers.Domain = $domain }
        }
        $hosts = & $split (& $ask 'Enter takes all hosts of the domain from the workbook. You can also name only the hosts to test.' 'ESX hosts, with commas in between (Enter = from the workbook)')
        if ($hosts) { $answers.EsxHost = @($hosts) }
        return $answers
    }
    do { $hosts = & $split (& $ask 'The management addresses of the hosts, because the script logs in there.' 'ESX hosts, with commas in between') } until ($hosts)
    $answers.EsxHost = @($hosts)
    if (-not $Bound.ContainsKey('VCenter')) { $value = & $ask 'Every host pings vCenter and looks up its name.' 'Name of vCenter (Enter = skip)'; if ($value) { $answers.VCenter = $value } }
    if (-not $Bound.ContainsKey('DnsName')) { $names = & $split (& $ask 'Every host also looks up these names in DNS.' 'Names of the NSX Managers and VCF Operations nodes, with commas in between (Enter = none)'); if ($names) { $answers.DnsName = @($names) } }
    return $answers
}

function Write-TestResult($Tests, $Nodes, [bool]$Complete) {
    # One line per host, every problem once with the hosts that have it, and one line that says it all.
    $color = @{ OK = 'Green'; Failed = 'Red'; Check = 'Yellow'; Unknown = 'Yellow' }
    $short = { param($Name) if ($Name -match '^[\d.]+$') { $Name } else { $Name.Split('.')[0] } }
    Write-Host ''
    Write-Host 'Results' -ForegroundColor Cyan
    foreach ($group in ($Tests | Group-Object { $_.Node.Address })) {
        $worst = 'Failed', 'Check', 'Unknown', 'OK' | Where-Object { $group.Group.Result -contains $_ } | Select-Object -First 1
        $parts = foreach ($type in 'Ping', 'DNS', 'Reverse DNS') { $mine = @($group.Group | Where-Object { $_.Type -eq $type }); if ($mine.Count) { "$type $(@($mine | Where-Object { $_.Result -eq 'OK' }).Count) of $($mine.Count) OK" } }
        Write-Host ('  {0,-9}' -f $worst.ToUpperInvariant()) -ForegroundColor $color[$worst] -NoNewline
        Write-Host "$(& $short $group.Group[0].Node.Name)  $($parts -join ', ')"
    }
    $tested = @($Nodes | Where-Object { $_.Connection }).Count
    $problems = @($Tests | Where-Object { $_.Result -ne 'OK' } | Group-Object { $_.Type, $_.Query, $_.Server, $_.Result, $_.Evidence -join '|' })
    if ($problems.Count) { Write-Host ''; Write-Host 'Problems' -ForegroundColor Cyan }
    foreach ($group in $problems) {
        $t = $group.Group[0]
        $where = if ($group.Count -eq $tested -and $tested -gt 1) { "all $tested hosts" } else { @($group.Group | ForEach-Object { & $short $_.Node.Name }) -join ', ' }
        Write-Host ('  {0,-9}' -f $t.Result) -ForegroundColor $color[$t.Result] -NoNewline
        Write-Host "$($t.Type) $($t.Role) $($t.Query)$(if ($t.Server -and $t.Node -ne $local) { " on DNS server $($t.Server)" }), from $where"
        Write-Host "           $($t.Evidence)" -ForegroundColor DarkGray
    }

    $number = @{}; foreach ($name in $color.Keys) { $number[$name] = @($Tests | Where-Object { $_.Result -eq $name }).Count }
    Write-Host ''
    foreach ($name in 'OK', 'Failed', 'Check', 'Unknown') { Write-Host "  $name $($number[$name])  " -ForegroundColor $(if ($number[$name]) { $color[$name] } else { 'DarkGray' }) -NoNewline }
    Write-Host ''
    if (-not $Tests.Count) { Write-Host '  Nothing could be tested. See the warnings.' -ForegroundColor Red }
    elseif ($number.Failed) { Write-Host "  $($number.Failed) of $($Tests.Count) tests failed." -ForegroundColor Red }
    elseif ($number.Check + $number.Unknown) { Write-Host "  Nothing failed, but $($number.Check + $number.Unknown) of $($Tests.Count) tests need a look." -ForegroundColor Yellow }
    elseif (-not $Complete) { Write-Host '  Everything that was tested is OK, but there are warnings.' -ForegroundColor Yellow }
    else { Write-Host "  All OK: all $($Tests.Count) tests." -ForegroundColor Green }
}
#endregion

#region ---------- Main ----------
$askInput = -not $WorkbookPath -and -not $EsxHost -and -not $Force
if ($askInput) {
    Write-Host ''
    Write-Host "Ping and DNS test $ScriptVersion" -ForegroundColor Cyan
    Write-Host '  Tests from every ESX host whether it can ping vCenter, and whether it finds vCenter, NSX Manager and VCF'
    Write-Host '  Operations in DNS. The script logs in to the hosts with SSH and changes nothing there. This computer does the'
    Write-Host '  DNS test too.'
    Write-Host ''
    Write-Host '  You need   SSH enabled on the hosts, and an account for it (usually root).'
    Write-Host '  Result     Colored results on screen and an Excel report.'
    Write-Host '  Help       Get-Help .\Test-VcfHostConnectivity.ps1 -Detailed shows all parameters.'
}
if (-not (Get-Command New-SSHSession -ErrorAction SilentlyContinue)) { throw 'This script needs the module Posh-SSH. Install it with: Install-Module Posh-SSH -Scope CurrentUser' }
if ($askInput) {
    $answers = Read-TestInput $PSBoundParameters
    $line = [ordered]@{}
    foreach ($name in $PSBoundParameters.Keys) { if ($name -notlike '*Credential' -and -not $answers.Contains($name)) { $line[$name] = $PSBoundParameters[$name] } }
    foreach ($name in $answers.Keys) { $line[$name] = $answers[$name]; Set-Variable -Name $name -Value $answers[$name] }
    Write-Host ''
    Write-Host 'Command line for next time:' -ForegroundColor Cyan
    Write-Host "  $(Format-CommandLine 'Test-VcfHostConnectivity.ps1' $line)"
    Write-Host ''
}
$warnings = New-Object System.Collections.Generic.List[string]
$nodes = New-Object System.Collections.Generic.List[object]
$tests = New-Object System.Collections.Generic.List[object]
$local = [pscustomobject]@{ Address = ''; Name = 'This computer'; IsWitness = $false; Connection = $null; DnsRead = $true; DnsServers = @('its own settings'); Problem = '' }
$Script:Log = New-Object System.Collections.Generic.List[string]

# What to look for: Role, Name and the planned Address
$targets = @(); $plannedDns = @()
$d = $Domain.ToLowerInvariant()
if ($WorkbookPath) {
    Write-Host 'Reading the workbook' -ForegroundColor Cyan
    $temp = Join-Path ([IO.Path]::GetTempPath()) "vcf-connectivity-$([guid]::NewGuid())"
    try { $overview = & (Join-Path $PSScriptRoot 'New-VcfFirewallOverview.ps1') -WorkbookPath $WorkbookPath -OutputFolder $temp -IncludeSameSubnet 6>$null }
    finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force } }

    $endpoint = { param($Pattern, $Name) ($overview.Endpoints | Where-Object { $_.Id -like $Pattern -or $_.Id -eq $Name } | Select-Object -First 1).Address }
    if (-not $EsxHost) { $EsxHost = @(Expand-Address (& $endpoint "ip_${d}_esxi_hosts*|$Domain" 'esx management ip addresses')) }
    if (-not $EsxHost) { throw 'The workbook has no addresses of ESX hosts. Use -EsxHost.' }
    if (-not $PSBoundParameters.ContainsKey('WitnessHost')) { $WitnessHost = Expand-Address (& $endpoint "ip_${d}_witness|$Domain" 'vsan witness ip address') | Select-Object -First 1 }
    $plannedDns = @($overview.Servers | Where-Object { $_.Role -eq 'DNS' } | ForEach-Object { $_.Address })
    foreach ($server in ($overview.Servers | Where-Object { $_.Role -ne 'DNS' -and $_.Domain -in $d, 'shared' })) {
        if ($server.Role -eq 'vCenter' -and $VCenter) { continue }
        if ($server.Name) { $targets += [pscustomobject]@{ Role = $server.Role; Name = $server.Name; Address = $(if ($null -ne (ConvertTo-IPNumber $server.Address)) { $server.Address.Trim() } else { '' }) } }
        elseif (-not $server.Optional) { $warnings.Add("The workbook has no name for $($server.Role), so it is not tested ($($server.Cell)).") }
    }
}
elseif (-not $EsxHost) { throw 'Give the management addresses of the ESX hosts with -EsxHost, or a workbook with -WorkbookPath.' }
if ($VCenter) { $targets = @([pscustomobject]@{ Role = 'vCenter'; Name = $VCenter; Address = '' }) + $targets }
foreach ($name in $DnsName) { if ($name -and $targets.Name -notcontains $name) { $targets += [pscustomobject]@{ Role = 'Other'; Name = $name; Address = '' } } }
# The names become part of a command on the hosts, so nothing but a host name or an address may get through
$targets = @(foreach ($target in $targets) {
        $target.Name = $target.Name.Trim().TrimEnd('.')
        if ($target.Name -match '^[A-Za-z0-9]([A-Za-z0-9._-]*[A-Za-z0-9])?$') { $target } else { $warnings.Add("'$($target.Name)' ($($target.Role)) is not a valid host name, so it is not tested.") }
    })
if (-not $targets.Count) { throw 'There is nothing to test. Give the name of vCenter with -VCenter, or other names with -DnsName.' }
$vc = $targets | Where-Object { $_.Role -eq 'vCenter' } | Select-Object -First 1
if (-not $vc) { $warnings.Add('The hosts do not ping vCenter, because its name is not known. Use -VCenter.') }
$lookups = @($targets | Where-Object { $null -eq (ConvertTo-IPNumber $_.Name) })

if (-not (Test-Path -LiteralPath $OutputFolder)) { [void](New-Item -ItemType Directory -Path $OutputFolder) }
$base = Join-Path (Resolve-Path -LiteralPath $OutputFolder).ProviderPath "$(if ($WorkbookPath) { $d } else { 'esx' })-connectivity-test-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
$file = "$base.xlsx"; $i = 1
while ((Test-Path -LiteralPath $file) -or (Test-Path -LiteralPath ($file -replace '\.xlsx$', '.log'))) { $i++; $file = "$base-$i.xlsx" }
$logFile = $file -replace '\.xlsx$', '.log'

if (-not $Credential) { $Credential = Get-Credential -UserName 'root' -Message 'SSH account for the ESX hosts' }
if (-not $Credential) { throw 'An account for SSH is needed.' }
if (-not $WitnessCredential) { $WitnessCredential = $Credential }

try {
    Write-Host 'Reading the hosts' -ForegroundColor Cyan
    foreach ($address in (@($EsxHost) + @($WitnessHost) | Where-Object { $_ } | Select-Object -Unique)) {
        $isWitness = $address -eq $WitnessHost
        $node = [pscustomobject]@{ Address = $address; Name = $address; IsWitness = $isWitness; Connection = $null; DnsRead = $false; DnsServers = @(); Problem = '' }
        $nodes.Add($node)
        try { $node.Connection = Connect-EsxHost $address $(if ($isWitness) { $WitnessCredential } else { $Credential }) $(if ($isWitness) { 'the witness' } else { 'ESX host' }) }
        catch { $node.Problem = "No SSH connection: $($_.Exception.Message)" }
        if (-not $node.Connection) {
            if (-not $node.Problem) { $node.Problem = 'No SSH connection.' }
            $warnings.Add("$address`: $($node.Problem)"); Write-Host "  FAILED  $address  $($node.Problem)" -ForegroundColor Red
            continue
        }
        $text = (Read-Remote $node 'esxcli system hostname get').Text
        if ($text -match '(?m)^\s*Fully Qualified Domain Name:\s*(\S+)' -or $text -match '(?m)^\s*Host Name:\s*(\S+)') { $node.Name = $Matches[1] }
        $read = Read-Remote $node 'esxcli network ip dns server list'
        if ($read.Usable -and $read.Text -match '(?m)^\s*DNS ?Servers:[ \t]*(.*)$') {
            $node.DnsRead = $true
            $node.DnsServers = @($Matches[1] -split '[,\s]+' | Where-Object { $_ -match '^[0-9A-Fa-f:.]+$' } | Select-Object -Unique)
        }
        Write-Host '  OK  ' -ForegroundColor Green -NoNewline; Write-Host "$($node.Name)  DNS servers: $(if (-not $node.DnsRead) { 'could not be read' } elseif ($node.DnsServers) { $node.DnsServers -join ', ' } else { 'none' })"
        # The witness can have DNS servers of its own site
        if ($plannedDns -and $node.DnsServers -and -not $isWitness -and (Compare-Object $plannedDns $node.DnsServers)) { $warnings.Add("$($node.Name): the host uses the DNS servers $($node.DnsServers -join ', '), but the workbook has $($plannedDns -join ', ').") }
    }
    $ready = @($nodes | Where-Object { $_.Connection })

    if ($lookups.Count) {
        Write-Host "Looking up $($lookups.Count) name(s) in DNS from $($ready.Count) host(s) and this computer" -ForegroundColor Cyan
        foreach ($node in $ready + $local) {
            foreach ($server in $(if ($node.DnsServers) { $node.DnsServers } else { '' })) {
                foreach ($target in $lookups) { $t = New-Test $node 'DNS' $target $target.Name $server; $t.Expected = $target.Address; $tests.Add($t) }
            }
        }
        Invoke-Lookup $tests
        Invoke-LocalLookup @($tests | Where-Object { $_.Node -eq $local })
        foreach ($t in $tests) { Resolve-Lookup $t }

        # The other way around, for the address that this server gives and otherwise the planned one
        $reverse = @(foreach ($t in ($tests | Where-Object { $_.Server })) {
                $found = (ConvertFrom-Lookup $t.Answer).Addresses
                $address = if ($t.Expected -and (-not $found.Count -or $found -contains $t.Expected)) { $t.Expected } else { $found | Select-Object -First 1 }
                if ($address) { $r = New-Test $t.Node 'Reverse DNS' $t $address $t.Server; $r.Expected = $t.Query; $r }
            })
        if ($reverse.Count) {
            Invoke-Lookup $reverse
            Invoke-LocalLookup @($reverse | Where-Object { $_.Node -eq $local })
            foreach ($t in $reverse) { Resolve-Lookup $t; $tests.Add($t) }
        }
    }

    if ($ready.Count -and $vc) {
        Write-Host "Pinging vCenter from $($ready.Count) host(s)" -ForegroundColor Cyan
        $pings = @(foreach ($node in $ready) {
                $address = if ($null -ne (ConvertTo-IPNumber $vc.Name)) { $vc.Name }
                else { $tests | Where-Object { $_.Node -eq $node -and $_.Type -eq 'DNS' -and $_.Query -eq $vc.Name } | ForEach-Object { (ConvertFrom-Lookup $_.Answer).Addresses } | Select-Object -First 1 }
                if (-not $address) { $address = $vc.Address }
                $t = New-Test $node 'Ping' $vc $address ''
                $tests.Add($t)
                if (-not $address) { $t.Query = $vc.Name; Set-Result $t 'Unknown' 'There is no address to ping: the host does not find vCenter in DNS, and no address is planned.'; continue }
                [pscustomobject]@{ Test = $t; Job = Start-Remote $node "vmkping -c 3 -W 2 $address 2>&1" 30 }
            })
        foreach ($ping in $pings) { $ping.Test.Answer = ((Receive-Remote $ping.Job) -replace '\s+', ' ').Trim(); Resolve-Ping $ping.Test }
    }
}
finally {
    foreach ($node in $nodes) { if ($node.Connection) { try { [void](Remove-SSHSession -SSHSession $node.Connection) } catch { Write-Verbose "Closing SSH: $($_.Exception.Message)" } } }
    if ($Script:Log.Count) { [IO.File]::WriteAllLines($logFile, $Script:Log.ToArray()) }
}
#endregion

#region ---------- Report ----------
$style = @{ OK = 5; Failed = 7; Check = 6; Unknown = 6 }
$rank = @{ Failed = 0; Check = 1; Unknown = 2; OK = 3 }
$typeRank = @{ Ping = 0; DNS = 1; 'Reverse DNS' = 2 }
$sorted = @($tests | Sort-Object { $rank[$_.Result] }, { $typeRank[$_.Type] }, { $_.Node.Name }, Server, Role)

$resultRows = New-Object System.Collections.Generic.List[object]
$resultRows.Add(@('Result', 'Test', 'From', 'Component', 'Name or address', 'DNS server', 'Evidence'))
foreach ($t in $sorted) { $resultRows.Add(@(@{ Text = $t.Result; Style = $style[$t.Result] }, $t.Type, $t.Node.Name, $t.Role, $t.Query, $t.Server, $t.Evidence)) }

$hostRows = New-Object System.Collections.Generic.List[object]
$hostRows.Add(@('Host', 'SSH address', 'Role', 'DNS servers', 'OK', 'Failed', 'Check', 'Unknown', 'Problem'))
foreach ($node in $nodes.ToArray() + @(if ($lookups.Count) { $local })) {
    $mine = @($tests | Where-Object { $_.Node -eq $node })
    $n = @{}; foreach ($name in $rank.Keys) { $n[$name] = @($mine | Where-Object { $_.Result -eq $name }).Count }
    $hostRows.Add(@($node.Name, $node.Address, $(if ($node -eq $local) { 'Client' } elseif ($node.IsWitness) { 'Witness' } else { 'ESX host' }), ($node.DnsServers -join ', '), [int]$n.OK, [int]$n.Failed, [int]$n.Check, [int]$n.Unknown, $node.Problem))
}

$summary = New-Object System.Collections.Generic.List[object]
$summary.Add(@(@{ Text = 'Ping and DNS test from the ESX hosts'; Style = 3 }))
$summary.Add(@('Workbook', $(if ($WorkbookPath) { Split-Path $WorkbookPath -Leaf } else { 'None' })))
if ($WorkbookPath) { $summary.Add(@('Domain', $Domain)) }
$summary.Add(@('Tested', "$(Get-Date -Format 'yyyy-MM-dd HH:mm') (Test-VcfHostConnectivity.ps1 $ScriptVersion)"))
$summary.Add(@('Log with the output of the hosts', (Split-Path $logFile -Leaf)))
$summary.Add(@())
$summary.Add(@(, @{ Text = 'Results'; Style = 4 }))
foreach ($line in @(
        , @('OK', 'The test gives the expected answer.')
        , @('Failed', 'There is no answer, or DNS does not know the name or the address.')
        , @('Check', 'There is an answer, but not the expected one. Or a part of the pings is lost.')
        , @('Unknown', 'The test cannot tell. See Evidence.'))) { $summary.Add(@(@{ Text = $line[0]; Style = $style[$line[0]] }, [int]@($tests | Where-Object { $_.Result -eq $line[0] }).Count, $line[1])) }
$summary.Add(@())
$summary.Add(@(, @{ Text = 'Warnings'; Style = 4 }))
if ($warnings.Count) { foreach ($w in $warnings) { $summary.Add(@($w)) } } else { $summary.Add(@('None')) }

Write-Xlsx $file @(
    @{ Name = 'Summary'; Rows = $summary; Widths = 34, 14, 100 }
    @{ Name = 'Results'; HeaderRow = $true; Rows = $resultRows; Widths = 11, 13, 32, 24, 34, 18, 90 }
    @{ Name = 'Hosts'; HeaderRow = $true; Rows = $hostRows; Widths = 34, 18, 12, 34, 8, 8, 8, 10, 60 }
)

Write-TestResult $sorted $nodes (-not $warnings.Count)
foreach ($w in $warnings) { Write-Host "  [WARN] $w" -ForegroundColor Yellow }
Write-Host ''
Write-Host "  Report  $file"
Write-Host "  Log     $logFile"
[pscustomobject]@{ File = $file; Log = $logFile; Tests = $sorted; Hosts = $nodes.ToArray(); Warnings = $warnings.ToArray() }
#endregion
