<#
.SYNOPSIS
    Tests from the ESX hosts whether the firewall lets the required vSAN and vSAN witness traffic through.

.DESCRIPTION
    Tests the vSAN rules of the port list (firewall\vcf-9.1-firewall-rules.json) between the real hosts, over SSH.
    With a Planning and Preparation Workbook the hosts come from the workbook and the rule numbers are those of
    New-VcfFirewallOverview.ps1. Without a workbook you give the hosts with -EsxHost and -WitnessHost.
    Started without a workbook and hosts, the script explains what it does and asks for them.

      1. Inspect  Reads the vmkernel ports, routes, connections and ESX firewall of every host.
      2. Plan     Shows which host tests which address and port, from which vmkernel port. Stops here with -PlanOnly.
      3. Listen   Captures packets on all hosts for some seconds. Normal vSAN traffic can already prove a rule.
      4. Test     Sends test packets for the rest (nc, vmkping), while both the source and the destination capture.
      5. Report   Writes an .xlsx file with the results and a list of blocked flows for the firewall team.

    A port counts as open when the packet reaches the destination. Nothing has to listen or answer there, so rules
    for a port without a service can be tested too. Every direction is a separate test.

    Result:

      Open        The packet reached the destination, or there is a connection.
      Blocked     The packet left the source and did not reach the destination.
      Check       The packet arrived, but the expected answer did not. Or large packets do not get through.
      Unknown     The test cannot tell. The column Evidence says why.
      Not tested  A host could not be reached or has no suitable vmkernel port.

    Traffic between hosts uses the vmkernel port that vSAN reports as 'vsan'. Traffic to the witness uses the
    port with the type 'witness', in VCF the management port vmk0. The script warns when a host has no such port,
    unless you use -SharedWitnessTraffic;
    vSAN then uses the 'vsan' port, and so does the test. The witness itself always uses its 'vsan' port.

    The script changes no settings on the hosts and writes no files there, unless you use -TemporaryVsanHost. It uses
    only tools that ESX has. A capture stops by itself, also when the connection is lost. SSH has to be enabled on every host; the script does not do that.

    Before a cluster is stretched, the hosts of availability zone 2 have no vSAN port to test from. With
    -TemporaryVsanHost the script makes one on such a host, after you agree, and removes it after the test. Traffic
    between that host and the witness uses its management port, so that part needs no temporary port.

    Needs the module Posh-SSH: Install-Module Posh-SSH -Scope CurrentUser
    Works in Windows PowerShell 5.1 and PowerShell 7.

.PARAMETER WorkbookPath
    The filled-in Planning and Preparation Workbook. Optional when you use -EsxHost. Without it the script cannot
    check whether the addresses that vSAN uses are the planned ones.

.PARAMETER Domain
    The domain in the workbook whose cluster is tested: Mgmt (default) or Wld.

.PARAMETER EsxHost
    Management addresses of the ESX hosts, separated by commas. Default: the hosts of the domain in the workbook, in both availability zones.

.PARAMETER WitnessHost
    Management address of the vSAN witness. Default: the witness in the workbook. Use '' to test without that
    witness. Without a workbook there is no witness unless you give its address here.

.PARAMETER Credential
    Account for SSH, usually root. The script asks for it when it is left out, and asks again for a host that refuses it.

.PARAMETER WitnessCredential
    Account for the witness. Default: the same as for the hosts.

.PARAMETER PlanOnly
    Only inspects the hosts and shows the plan. No captures and no test packets.

.PARAMETER Force
    Does not ask for confirmation, for another password or for missing input.

.PARAMETER AcceptHostKey
    Accepts the SSH key of a host that Posh-SSH does not know yet. Without it Posh-SSH asks for every new host.

.PARAMETER IncludeSameSubnet
    Also tests between hosts in one subnet. No firewall sees that traffic; use it to try the script.

.PARAMETER SharedWitnessTraffic
    For a stretched cluster without witness traffic separation: the ESX hosts talk to the vSAN witness from their vSAN
    addresses. By default they use their management address (vmk0), as in the VCF design. The test always uses the port
    that vSAN uses; this choice decides which rules and addresses it is compared with.

.PARAMETER TemporaryVsanHost
    Management address of one ESX host without vSAN, such as a host for availability zone 2 before the stretch. The
    script makes a temporary vmkernel port there. Best before the host is commissioned, because SDDC Manager expects
    a host with only its management port. Needs the three parameters below.

.PARAMETER TemporaryVsanAddress
    A free vSAN address for that port with the length of the subnet, such as 198.51.100.74/26. Use an address that is in
    the firewall request and that no host has yet, such as the last one of the vSAN pool of availability zone 2.

.PARAMETER TemporaryVsanGateway
    The gateway of that subnet.

.PARAMETER TemporaryVsanVlan
    The VLAN of vSAN in that availability zone. 0 is no VLAN.

.PARAMETER TemporaryVsanNic
    A free network card for the port, such as vmnic2. Only needed when the vSAN VLAN is not on the network card of the
    management port. The script then makes a temporary switch too.

.PARAMETER ListenSeconds
    How long to listen for normal vSAN traffic before the test. Default: 10.

.PARAMETER OutputFolder
    Folder for the report and the log. Default: .\vcf-specs. Every run writes new files. The log has the commands and
    the output of the hosts, also with -PlanOnly. It has no passwords.

.PARAMETER CustomRulesPath
    Your own rules and corrections. See New-VcfFirewallOverview.ps1.

.EXAMPLE
    .\Test-VcfFirewallPorts.ps1

    Explains the test and asks for the input.

.EXAMPLE
    .\Test-VcfFirewallPorts.ps1 -WorkbookPath .\pnp.xlsx -PlanOnly

.EXAMPLE
    .\Test-VcfFirewallPorts.ps1 -WorkbookPath .\pnp.xlsx

.EXAMPLE
    .\Test-VcfFirewallPorts.ps1 -EsxHost 10.0.0.11, 10.0.1.11 -WitnessHost 10.0.2.11

    Without a workbook.

.EXAMPLE
    .\Test-VcfFirewallPorts.ps1 -EsxHost 10.0.0.11, 10.0.0.12 -IncludeSameSubnet

    Tries the script on a cluster in one subnet, without a witness.

.EXAMPLE
    .\Test-VcfFirewallPorts.ps1 -EsxHost 10.0.0.11 -WitnessHost 10.0.2.11 -TemporaryVsanHost 10.0.1.11 -TemporaryVsanAddress 10.1.1.74/24 -TemporaryVsanGateway 10.1.1.1 -TemporaryVsanVlan 1612

    Before the stretch: tests with a temporary vSAN port on a host for availability zone 2.

.NOTES
    Version 1.7

    1.7  -TemporaryVsanHost makes a temporary vSAN port on a host without vSAN, to test before the cluster is stretched.

    1.6  Expects the traffic to the witness on the management address of the hosts (witness traffic separation).
         -SharedWitnessTraffic for a cluster without that separation.
    1.5  Tries again when a host answers with an error, such as 'Unable to get connection list'.
    1.4  Explains itself and asks for the input when it is started without hosts and workbook. Results in color.
    1.3  Does not use the command tr on the hosts, because its output is empty on ESX 9.0.2. Logs all error output.
    1.2  Also tests ports that the ESX firewall of the destination does not allow, with a capture in front of that firewall.
    1.1  TCP is judged by the captured answer instead of the text of nc. Writes a log. Reports data that a host did not give.
    1.0  First version.
#>
[CmdletBinding()]
param(
    [string]$WorkbookPath,
    [ValidateSet('Mgmt', 'Wld')][string]$Domain = 'Mgmt',
    [string[]]$EsxHost,
    [string]$WitnessHost,
    [System.Management.Automation.PSCredential]$Credential,
    [System.Management.Automation.PSCredential]$WitnessCredential,
    [switch]$PlanOnly,
    [switch]$Force,
    [switch]$AcceptHostKey,
    [switch]$IncludeSameSubnet,
    [switch]$SharedWitnessTraffic,
    [string]$TemporaryVsanHost,
    [string]$TemporaryVsanAddress,
    [string]$TemporaryVsanGateway,
    [ValidateRange(0, 4094)][Nullable[int]]$TemporaryVsanVlan,
    [string]$TemporaryVsanNic,
    [ValidateRange(5, 120)][int]$ListenSeconds = 10,
    [string]$OutputFolder = (Join-Path (Get-Location) 'vcf-specs'),
    [string]$CustomRulesPath
)

$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.7'
$RoundSeconds = 14   # length of the capture in a test round: 3 to start, about 5 for the tests, the rest is margin
$ProbeStart = 3
foreach ($name in 'Read-Path.ps1', 'Read-Answer.ps1', 'Write-Xlsx.ps1', 'Esx-Ssh.ps1', 'Temporary-Port.ps1') { . (Join-Path (Join-Path $PSScriptRoot 'lib') $name) }
. (Join-Path (Join-Path $PSScriptRoot 'lib') 'Merge-CustomRules.ps1')
. (Join-Path (Join-Path $PSScriptRoot 'lib') 'Set-WitnessTraffic.ps1')

#region ---------- Addresses ----------
function Test-AddressInList([string]$Address, [string[]]$List) {
    # Is the address in a list of addresses, ranges (a-b) and subnets (a/24)? $null when the list has none of these.
    $ip = ConvertTo-IPNumber $Address; $known = $false
    foreach ($item in $List) {
        $item = "$item".Trim()
        if ($item -match '^([\d.]+)/(\d+)$') { $size = [int64][math]::Pow(2, 32 - [int]$Matches[2]); $first = ConvertTo-IPNumber $Matches[1]; if ($null -eq $first) { continue }; $first -= $first % $size; $last = $first + $size - 1 }
        elseif ($item -match '^([\d.]+)-([\d.]+)$') { $end = $Matches[2]; $first = ConvertTo-IPNumber $Matches[1]; $last = ConvertTo-IPNumber $end }
        else { $first = ConvertTo-IPNumber $item; $last = $first }
        if ($null -eq $first -or $null -eq $last) { continue }
        $known = $true
        if ($ip -ge $first -and $ip -le $last) { return $true }
    }
    if ($known) { return $false }
    return $null
}
function Test-SameSubnet($A, $B) {
    $a1 = ConvertTo-IPNumber $A.Address; $b1 = ConvertTo-IPNumber $B.Address
    foreach ($mask in $A.Netmask, $B.Netmask) { $m = ConvertTo-IPNumber $mask; if (($a1 -band $m) -ne ($b1 -band $m)) { return $false } }
    return $true
}
#endregion

#region ---------- Read the hosts ----------
$InventoryCommands = [ordered]@{
    HostName    = 'esxcli system hostname get'
    Version     = 'esxcli system version get'
    Vsan        = 'esxcli vsan network list'
    Address     = 'esxcli network ip interface ipv4 address list'
    Interface   = 'esxcli network ip interface list'
    Connection  = 'esxcli network ip connection list'
    Firewall    = 'esxcli network firewall get'
    Ruleset     = 'esxcli network firewall ruleset list'
    RulesetRule = 'esxcli network firewall ruleset rule list'
    AllowedIp   = 'esxcli network firewall ruleset allowedip list'
}

function ConvertFrom-VsanNetwork([string]$Text) {
    # vmkernel ports with their vSAN traffic type
    $name = $null
    foreach ($line in ($Text -split "`r?`n")) {
        if ($line -match '^\s*VmkNic Name:\s*(\S+)') { $name = $Matches[1] }
        elseif ($name -and $line -match '^\s*Traffic Type:\s*(\S+)') { [pscustomobject]@{ Name = $name; Type = $Matches[1] }; $name = $null }
    }
}
function ConvertFrom-Connection([string]$Text) {
    foreach ($line in ($Text -split "`r?`n")) {
        if ($line -match '^(tcp|udp)\S*\s+\d+\s+\d+\s+(\S+):(\d+)\s+(\S+):(\d+)\s*(LISTEN|ESTABLISHED)?') {
            [pscustomobject]@{ Protocol = $Matches[1].ToUpperInvariant(); Local = $Matches[2]; LocalPort = [int]$Matches[3]; Remote = $Matches[4]; RemotePort = [int]$Matches[5]; State = "$($Matches[6])" }
        }
    }
}
function ConvertFrom-EsxFirewall($Output) {
    # Rules of the rulesets that are enabled, with the addresses they allow. Enabled is $null when the output is not understood.
    $enabled = if ($Output.Firewall -match '(?m)^\s*Enabled:\s*(true|false)') { $Matches[1] -eq 'true' } else { $null }
    $sets = @{}
    foreach ($line in ($Output.Ruleset -split "`r?`n")) { if ($line -match '^(\S+)\s+(true|false)\b') { $sets[$Matches[1]] = [pscustomobject]@{ Enabled = $Matches[2] -eq 'true'; Allowed = @() } } }
    foreach ($line in ($Output.AllowedIp -split "`r?`n")) { if ($line -match '^(\S+)\s+(\S.*?)\s*$' -and $sets.ContainsKey($Matches[1])) { $sets[$Matches[1]].Allowed = @($Matches[2] -split '[,\s]+') } }
    $rules = foreach ($line in ($Output.RulesetRule -split "`r?`n")) {
        if ($line -match '^(\S+)\s+(Inbound|Outbound)\s+(TCP|UDP)\s+Dst\s+(\d+)\s+(\d+)' -and $sets.ContainsKey($Matches[1]) -and $sets[$Matches[1]].Enabled) {
            [pscustomobject]@{ Direction = $Matches[2]; Protocol = $Matches[3]; First = [int]$Matches[4]; Last = [int]$Matches[5]; Allowed = $sets[$Matches[1]].Allowed }
        }
    }
    return [pscustomobject]@{ Enabled = $enabled; Rules = @($rules); Readable = $enabled -eq $false -or ($sets.Count -and @($rules).Count) }
}
function Test-EsxFirewall($Firewall, [string]$Direction, [string]$Protocol, [int]$Port, [string]$Peer) {
    # Does the firewall of the host itself allow this? $null when that is not known.
    if ($Protocol -eq 'ICMP' -or $Firewall.Enabled -eq $false) { return $true }
    if (-not $Firewall.Readable) { return $null }
    foreach ($rule in $Firewall.Rules) {
        if ($rule.Direction -ne $Direction -or $rule.Protocol -ne $Protocol -or $Port -lt $rule.First -or $Port -gt $rule.Last) { continue }
        if ($rule.Allowed -contains 'All' -or (Test-AddressInList $Peer $rule.Allowed)) { return $true }
    }
    return $false
}

function Read-EsxHost($EsxNode, $Output) {
    # Fills in the vmkernel ports, connections and firewall of a host.
    if ($Output.HostName -match '(?m)^\s*Fully Qualified Domain Name:\s*(\S+)') { $EsxNode.Name = $Matches[1] } elseif ($Output.HostName -match '(?m)^\s*Host Name:\s*(\S+)') { $EsxNode.Name = $Matches[1] }
    if ($Output.Version -match '(?m)^\s*Version:\s*(\S+)') { $EsxNode.Version = $Matches[1] }
    $mtu = @{}; $name = $null
    foreach ($line in ($Output.Interface -split "`r?`n")) { if ($line -match '^\s*Name:\s*(\S+)') { $name = $Matches[1] } elseif ($name -and $line -match '^\s*MTU:\s*(\d+)') { $mtu[$name] = [int]$Matches[1] } }
    $types = @(ConvertFrom-VsanNetwork $Output.Vsan)
    $EsxNode.Ports = @(foreach ($line in ($Output.Address -split "`r?`n")) {
            if ($line -notmatch '^(vmk\d+)\s+(\d[\d.]+)\s+(\d[\d.]+)') { continue }
            $vmk = $Matches[1]; $ip = $Matches[2]; $mask = $Matches[3]
            [pscustomobject]@{ Node = $EsxNode; Name = $vmk; Address = $ip; Netmask = $mask; Mtu = $mtu[$vmk]; Types = @($types | Where-Object { $_.Name -eq $vmk } | ForEach-Object { $_.Type }) }
        })
    $EsxNode.Connections = @(ConvertFrom-Connection $Output.Connection)
    $EsxNode.Firewall = ConvertFrom-EsxFirewall $Output
    foreach ($type in ($types | Where-Object { $_.Name -notin $EsxNode.Ports.Name })) { $warnings.Add("$($EsxNode.Name): $($type.Name) carries $($type.Type) traffic but has no IPv4 address. IPv6 is not tested.") }
}
function Get-TrafficPort($EsxNode, [string]$Purpose) {
    # The vmkernel ports for traffic between hosts (vsan) or with the witness (witness).
    if ($Purpose -eq 'witness' -and -not $EsxNode.IsWitness) {
        $ports = @($EsxNode.Ports | Where-Object { $_.Types -contains 'witness' })
        if ($ports.Count) { return $ports }
    }
    return @($EsxNode.Ports | Where-Object { $_.Types -contains 'vsan' })
}
#endregion

#region ---------- Capture and test ----------
function Get-CaptureCommand([string]$Vmk, [string[]]$Peers, [int[]]$Ports, [int]$Seconds) {
    # Start of TCP connections and the answer to it (SYN and RST), UDP and ping. Established vSAN traffic is far too much to capture.
    $filter = 'icmp'
    if ($Ports.Count) { $filter = "icmp or ((tcp[13] & 6 != 0 or udp) and ($(@($Ports | ForEach-Object { "port $_" }) -join ' or ')))" }
    $filter = "($(@($Peers | ForEach-Object { "host $_" }) -join ' or ')) and ($filter)"
    # The shell on the host stops the capture, so it also ends when this computer loses the connection.
    return "tcpdump-uw -l -n -i $Vmk '$filter' 2>&1 & p=`$!; trap 'kill `$p 2>/dev/null' HUP INT TERM; sleep $Seconds; kill `$p; wait `$p 2>/dev/null; true"
}
function ConvertFrom-Capture([string]$Text, [string]$Vmk) {
    # Counts packets as "protocol|source|destination|port". The answers to a TCP connection count as ACCEPT or REFUSE,
    # with the source and destination of the connection itself.
    $seen = @{}
    foreach ($line in ($Text -split "`r?`n")) {
        if ($line -match ' IP (\d+\.\d+\.\d+\.\d+) > (\d+\.\d+\.\d+\.\d+): ICMP echo request') { $key = "ICMP|$($Matches[1])|$($Matches[2])|0" }
        elseif ($line -match ' IP (\d+\.\d+\.\d+\.\d+)\.(\d+) > (\d+\.\d+\.\d+\.\d+)\.(\d+): (.*)$') {
            $from = $Matches[1]; $fromPort = $Matches[2]; $to = $Matches[3]; $port = $Matches[4]; $rest = $Matches[5]
            $flags = if ($rest -match '^Flags \[([^\]]*)\]') { $Matches[1] } else { $null }
            if ($null -eq $flags) { $key = "UDP|$from|$to|$port" }
            elseif ($flags -match 'R') { $key = "REFUSE|$to|$from|$fromPort" }
            elseif ($flags -notmatch 'S') { continue }
            elseif ($flags -match '\.') { $key = "ACCEPT|$to|$from|$fromPort" }
            else { $key = "TCP|$from|$to|$port" }
        }
        else { continue }
        $seen[$key] = 1 + $seen[$key]
    }
    $complete = $Text -match "listening on $Vmk\b" -and $Text -match '\d+ packets? captured' -and $Text -notmatch '(?m)^\s*[1-9]\d* packets? dropped by kernel'
    return [pscustomobject]@{ Seen = $seen; Complete = $complete }
}

function Get-SwitchCaptureCommand([string]$Vmk, $Tests, [int]$Seconds) {
    # Captures where the virtual switch hands the packet to the vmkernel port, before the ESX firewall. One filter takes one
    # port, so every test has its own capture. It stops at the first packet. Without a packet it ends after the given time;
    # "running" then shows that it did not stop earlier. Every line of output starts with @@.
    $parts = foreach ($t in $Tests) {
        $option = if ($t.Protocol -eq 'UDP') { '--dstudpport' } else { '--dstport' }
        "(r=`$(pktcap-uw --vmk $Vmk --dir 1 --srcip $($t.From.Address) $option $($t.Port) -c 1 2>&1 & p=`$!; trap 'kill `$p 2>/dev/null' HUP TERM; sleep $Seconds; kill -INT `$p 2>/dev/null && echo running; sleep 1; kill `$p 2>/dev/null; wait `$p 2>/dev/null); echo ""@@ $($t.Protocol) $($t.Port) $($t.From.Address)"" `$r) &"
    }
    return "set -f; $($parts -join ' ') wait"   # echo with `$r without quotes puts the output on one line; set -f leaves [1] and * alone
}
function ConvertFrom-SwitchCapture([string]$Text) {
    # "protocol|source|port" with Seen, or $false when the capture ran until the end without a packet. No entry when it did not work.
    $found = @{}
    foreach ($line in ($Text -split "`r?`n")) {
        if ($line -notmatch '^@@ (\w+) (\d+) (\S+) (.*)$') { continue }
        $key = "$($Matches[1])|$($Matches[3])|$($Matches[2])"; $port = $Matches[2]; $rest = $Matches[4]
        if ($rest -match 'Captured at ') { $found[$key] = $true }
        elseif ($rest -match "session filter destination \D*\b$port\b" -and $rest -match 'Listen on port' -and $rest -match '\brunning\b') { $found[$key] = $false }
    }
    return $found
}

function Get-ProbeCommand($Tests) {
    # All tests from one vmkernel port to one address, at the same time. Every line of output starts with @@.
    $parts = foreach ($t in $Tests) {
        $from = $t.From.Address; $to = $t.To.Address
        switch ($t.Protocol) {
            'TCP' { "(r=`$(nc -z -v -w 3 -s $from $to $($t.Port) 2>&1); echo ""@@ TCP $($t.Port)"" `$r) &" }
            'UDP' { "(for i in 1 2 3; do echo test | nc -u -w 1 -s $from $to $($t.Port) >/dev/null 2>&1; done; echo ""@@ UDP $($t.Port) sent"") &" }
            'ICMP' {
                "(r=`$(vmkping -I $($t.From.Name) -c 3 -W 2 $to 2>&1 | grep received); echo ""@@ PING 0 `$r"") &"
                if ($t.Size) { "(r=`$(vmkping -I $($t.From.Name) -d -s $($t.Size) -c 3 -W 2 $to 2>&1 | grep received); echo ""@@ SIZE 0 `$r"") &" }
            }
        }
    }
    return "set -f; $($parts -join ' ') wait"   # echo with `$r without quotes puts the output on one line; set -f leaves [1] and * alone
}

function Invoke-Capture($Tests, [int]$Seconds, [switch]$Send) {
    # Captures on every vmkernel port in the tests and, with -Send, sends the test packets meanwhile.
    # Adds the evidence to the tests.
    $jobs = New-Object System.Collections.Generic.List[object]
    $watch = [System.Diagnostics.Stopwatch]::StartNew()
    $captures = @{}
    foreach ($group in (@($Tests | ForEach-Object { $_.From; $_.To }) | Group-Object { "$($_.Node.Address)|$($_.Name)" })) {
        $port = $group.Group[0]
        $mine = @($Tests | Where-Object { $_.From -eq $port -or $_.To -eq $port })
        $peers = @($mine | ForEach-Object { $_.From.Address; $_.To.Address } | Where-Object { $_ -ne $port.Address } | Select-Object -Unique)
        $numbers = @($mine | Where-Object { $_.Protocol -ne 'ICMP' } | ForEach-Object { $_.Port } | Sort-Object -Unique)
        $jobs.Add([pscustomobject]@{ Key = $group.Name; Vmk = $port.Name; Job = Start-Remote $port.Node (Get-CaptureCommand $port.Name $peers $numbers $Seconds) ($Seconds + 30) })
    }
    $late = $false; $switchJobs = @()
    if ($Send) {
        # tcpdump-uw does not see a packet that the ESX firewall of the destination drops
        $closed = @($Tests | Where-Object { $_.Protocol -ne 'ICMP' -and -not (Test-EsxFirewall $_.To.Node.Firewall 'Inbound' $_.Protocol $_.Port $_.From.Address) })
        $switchJobs = @(foreach ($group in ($closed | Group-Object { "$($_.To.Node.Address)|$($_.To.Name)" })) {
                $to = $group.Group[0].To
                [pscustomobject]@{ Tests = $group.Group; Job = Start-Remote $to.Node (Get-SwitchCaptureCommand $to.Name $group.Group $Seconds) ($Seconds + 30) }
            })
        Start-Sleep -Seconds $ProbeStart
        $probes = @(foreach ($group in ($Tests | Group-Object { "$($_.From.Node.Address)|$($_.From.Name)|$($_.To.Address)" })) {
                [pscustomobject]@{ Tests = $group.Group; Job = Start-Remote $group.Group[0].From.Node (Get-ProbeCommand $group.Group) 30 }
            })
        foreach ($probe in $probes) {
            $answers = @{}
            foreach ($line in ((Receive-Remote $probe.Job) -split "`r?`n")) { if ($line -match '^@@ (\w+) (\d+) ?(.*)$') { $answers["$($Matches[1])|$($Matches[2])"] = $Matches[3] } }
            foreach ($t in $probe.Tests) {
                $t.Sent = $true
                if ($t.Protocol -eq 'ICMP') { $t.Answer = "$($answers['PING|0'])"; $t.SizeAnswer = "$($answers['SIZE|0'])" } else { $t.Answer = "$($answers["$($t.Protocol)|$($t.Port)"])" }
            }
        }
        # Packets that were sent after the capture ended prove nothing.
        $late = $watch.Elapsed.TotalSeconds -gt $Seconds - 1
    }
    foreach ($j in $jobs) { $captures[$j.Key] = ConvertFrom-Capture (Receive-Remote $j.Job) $j.Vmk }
    foreach ($j in $switchJobs) {
        $found = ConvertFrom-SwitchCapture (Receive-Remote $j.Job)
        foreach ($t in $j.Tests) {
            $value = $found["$($t.Protocol)|$($t.From.Address)|$($t.Port)"]
            $t.AtSwitch = $value -eq $true; $t.SwitchCaptured = $null -ne $value -and -not $late
        }
    }
    foreach ($t in $Tests) {
        $key = "$($t.Protocol)|$($t.From.Address)|$($t.To.Address)|$($t.Port)"
        $source = $captures["$($t.From.Node.Address)|$($t.From.Name)"]; $target = $captures["$($t.To.Node.Address)|$($t.To.Name)"]
        $t.Left = [int]$source.Seen[$key]; $t.Arrived = [int]$target.Seen[$key]
        $flow = "$($t.From.Address)|$($t.To.Address)|$($t.Port)"
        if ($t.Protocol -eq 'TCP') { $t.Accepted = [int]$source.Seen["ACCEPT|$flow"]; $t.AcceptLeft = [int]$target.Seen["ACCEPT|$flow"]; $t.Refused = [int]$source.Seen["REFUSE|$flow"] }
        $t.Captured = $source.Complete -and $target.Complete -and -not $late
    }
}

function Test-Listener($Test) {
    # Does a service on the destination listen on this address and port?
    return [bool]@($Test.To.Node.Connections | Where-Object { $_.Protocol -eq $Test.Protocol -and $_.LocalPort -eq $Test.Port -and $_.State -notin 'ESTABLISHED' -and $_.Local -in $Test.To.Address, '0.0.0.0', '[::]', '*' }).Count
}
function Set-Result($Test, [string]$Result, [string]$Evidence) { $Test.Result = $Result; $Test.Evidence = $Evidence }

function Resolve-Test($Test) {
    # Turns the evidence into a result. Leaves the result empty when a test packet is still needed.
    $t = $Test
    $route = "$($t.From.Name) of $($t.From.Node.Name)"
    if ($t.Protocol -eq 'TCP') {
        $live = @($t.To.Node.Connections | Where-Object { $_.State -eq 'ESTABLISHED' -and $_.Local -eq $t.To.Address -and $_.LocalPort -eq $t.Port -and $_.Remote -eq $t.From.Address }).Count
        if ($live) { Set-Result $t 'Open' "The source has $live connection(s) to this port."; return }
        if ($t.Accepted -or $t.Answer -match 'succeeded') { Set-Result $t 'Open' 'The destination accepted the connection.'; return }
    }
    if ($t.Protocol -eq 'ICMP' -and $t.Answer -match '(\d+) packets received' -and [int]$Matches[1] -gt 0) {
        if ($t.Size -and $t.SizeAnswer -notmatch '[1-9]\d* packets received') { Set-Result $t 'Check' "Ping works, but packets of $($t.Size + 28) bytes (the MTU of the vmkernel ports) do not get through. Check the MTU on the path; this is not a firewall rule." }
        else { Set-Result $t 'Open' "Ping works$(if ($t.Size) { ", also with packets of $($t.Size + 28) bytes" })." }
        return
    }
    if ($t.Arrived) {
        $odd = if ($t.Sent -and -not $t.Left) { " It did not leave through $route`: check the routes of the source." }
        if (-not $t.Sent) { Set-Result $t 'Open' 'Normal traffic from the source arrives at the destination.' }
        elseif ($t.Protocol -eq 'ICMP') { Set-Result $t 'Check' "The ping arrives, but the answer does not come back.$odd" }
        elseif ($t.AcceptLeft) { Set-Result $t 'Check' "The packet arrives and the destination accepts the connection, but that answer does not come back. Check the way back.$odd" }
        elseif ($t.Protocol -eq 'TCP' -and -not $t.Refused -and (Test-Listener $t)) { Set-Result $t 'Check' "The packet arrives and a service listens, but it does not answer. The firewall lets the packet through.$odd" }
        else {
            $service = if (-not $t.To.Node.Connections.Count) { 'Whether something listens there could not be read.' } elseif (Test-Listener $t) { 'A service listens there.' } else { 'Nothing listens there, which is fine for this test.' }
            Set-Result $t 'Open' "The packet arrives at the destination. $service$odd"
        }
        return
    }
    if ($t.AtSwitch) {
        Set-Result $t 'Open' "The packet arrives at the destination host. The ESX firewall of $($t.To.Node.Name) does not allow this port (inbound), so the host itself drops it.$(if (-not $t.Left) { " It did not leave through $route`: check the routes of the source." })"
        return
    }
    # From here on the packet did not arrive. Several packets of normal UDP traffic say as much as a test packet.
    if (-not $t.Sent -and -not ($t.Protocol -eq 'UDP' -and $t.Left -ge 3 -and $t.Captured)) { return }
    if (-not $t.Captured) { Set-Result $t 'Unknown' 'The capture on the source or the destination did not work, or packets were lost in it.'; return }
    if (-not $t.Left) { Set-Result $t 'Unknown' "The test packet did not leave through $route. Check the routes of the source."; return }
    foreach ($side in @(@{ Node = $t.From.Node; Direction = 'Outbound'; Peer = $t.To.Address }, @{ Node = $t.To.Node; Direction = 'Inbound'; Peer = $t.From.Address })) {
        $allowed = Test-EsxFirewall $side.Node.Firewall $side.Direction $t.Protocol $t.Port $side.Peer
        if ($allowed -or ($side.Direction -eq 'Inbound' -and $t.SwitchCaptured)) { continue }   # the second capture is in front of the inbound firewall
        $reason = if ($null -eq $allowed) { 'could not be read' } else { "does not allow this port ($($side.Direction.ToLowerInvariant()))" }
        Set-Result $t 'Unknown' "The packet did not arrive, but the ESX firewall of $($side.Node.Name) $reason, so it can be the cause."
        return
    }
    $how = if ($t.Refused -or $t.Answer -match 'refused') { ' Something in between refused the connection.' } elseif (-not $t.Sent) { ' Seen with normal traffic.' }
    Set-Result $t 'Blocked' "The packet left the source and did not arrive at the destination.$how"
}
#endregion

#region ---------- Screen ----------
function Read-TestInput($Bound) {
    # Asks for what is not given as a parameter. Returns the parameters to add.
    $answers = [ordered]@{}
    $ask = { param($Explanation, $Question, $Default) Write-Host ''; foreach ($line in $Explanation) { Write-Host "  $line" -ForegroundColor Gray }; Read-Answer $Question $Default }

    $default = if (@(Get-ChildItem -Path . -Filter '*.xlsx' -File -ErrorAction SilentlyContinue).Count) { 'y' } else { 'n' }
    if ((& $ask @('A filled-in Planning and Preparation Workbook is optional. With it, the script finds the hosts itself', 'and checks whether vSAN uses the planned addresses.') 'Use a workbook? (y/n)' $default) -match '^y') {
        $answers.WorkbookPath = Read-Workbook
        if (-not $Bound.ContainsKey('Domain')) {
            do { $domain = & $ask 'Mgmt is the management domain, Wld the workload domain.' 'Domain: Mgmt or Wld' 'Mgmt' } until ($domain -in 'Mgmt', 'Wld')
            if ($domain -ne 'Mgmt') { $answers.Domain = $domain }
        }
        $hosts = @((& $ask 'Enter takes all hosts of the domain from the workbook. You can also name only the hosts to test.' 'ESX hosts, with commas in between (Enter = from the workbook)') -split '[,\s]+' | Where-Object { $_ })
        if ($hosts) { $answers.EsxHost = $hosts }
    }
    else {
        while ($true) {
            $hosts = @((& $ask @('The management addresses (vmk0) of the hosts, because the script logs in there. It finds the vSAN', 'addresses itself. For a stretched cluster, give at least one host in each availability zone.') 'ESX hosts, with commas in between') -split '[,\s]+' | Where-Object { $_ } | Select-Object -Unique)
            $witness = if ($Bound.ContainsKey('WitnessHost')) { $Bound.WitnessHost } else { & $ask 'The management address of the vSAN witness. Only a stretched or two-node cluster has one.' 'Witness (Enter = none)' }
            if ($hosts.Count + [int][bool]$witness -ge 2 -and $hosts.Count) { break }
            Write-Host '  The test needs two hosts, or one host and the witness.' -ForegroundColor Red
        }
        $answers.EsxHost = $hosts
        if ($witness) { $answers.WitnessHost = $witness }
    }
    if (-not $Bound.ContainsKey('IncludeSameSubnet') -and (& $ask @('Traffic between hosts in the same subnet does not pass the external firewall, so it is normally left out.', 'Choose y to try the script on a cluster in one subnet.') 'Also test within a subnet? (y/n)' 'n') -match '^y') { $answers.IncludeSameSubnet = $true }
    if (-not @($Bound.Keys -like 'TemporaryVsan*').Count) {
        $address = & $ask @('Before a cluster is stretched, a host for availability zone 2 has no vSAN port to test from. The script can make a', 'temporary one on one host, and removes it after the test. Best before the host is commissioned.') 'Host without vSAN for a temporary port (Enter = none)'
        if ($address) {
            $answers.TemporaryVsanHost = $address
            $answers.TemporaryVsanAddress = & $ask @('A vSAN address that is in the firewall request and that no host uses yet,', 'such as the last one of the vSAN pool of availability zone 2.') 'Address with the length of the subnet, such as 198.51.100.74/26'
            $answers.TemporaryVsanGateway = & $ask 'The gateway of that vSAN subnet.' 'Gateway'
            do { $vlan = & $ask 'The VLAN of vSAN in that availability zone. 0 is no VLAN.' 'VLAN' } until ($vlan -match '^\d{1,4}$' -and [int]$vlan -le 4094)
            $answers.TemporaryVsanVlan = [int]$vlan
            $nic = & $ask 'Only when the vSAN VLAN is not on the network card of the management port: a free card, such as vmnic2.' 'Network card (Enter = the one of the management port)'
            if ($nic) { $answers.TemporaryVsanNic = $nic }
        }
    }
    return $answers
}

function Write-TestResult($Tests, $ServiceText, [bool]$Complete) {
    # The results per pair of hosts, and one line that says it all. Green only when everything is tested and open.
    $color = @{ Open = 'Green'; Blocked = 'Red'; Check = 'Yellow'; Unknown = 'Yellow' }
    $label = { param($Port) "$(if ($Port.Node.Name -match '^[\d.]+$') { $Port.Node.Name } else { $Port.Node.Name.Split('.')[0] }) ($($Port.Address))" }
    $groups = foreach ($group in ($Tests | Group-Object { "$($_.From.Address)|$($_.To.Address)" })) {
        $worst = 'Blocked', 'Check', 'Unknown', 'Open' | Where-Object { $group.Group.Result -contains $_ } | Select-Object -First 1
        [pscustomobject]@{ Tests = $group.Group; Worst = $worst; Text = "$(& $label $group.Group[0].From) -> $(& $label $group.Group[0].To)" }
    }
    $good = @($groups | Where-Object { $_.Worst -eq 'Open' }); $bad = @($groups | Where-Object { $_.Worst -ne 'Open' })

    Write-Host ''
    Write-Host 'Results' -ForegroundColor Cyan
    foreach ($g in ($good | Select-Object -First 20)) {
        Write-Host '  OPEN     ' -ForegroundColor Green -NoNewline; Write-Host "$($g.Text)  all $($g.Tests.Count) tests"
    }
    if ($good.Count -gt 20) { Write-Host '  OPEN     ' -ForegroundColor Green -NoNewline; Write-Host "$($good.Count - 20) more pairs of hosts, all tests" }
    foreach ($g in $bad) {
        Write-Host ('  {0,-9}' -f $g.Worst.ToUpperInvariant()) -ForegroundColor $color[$g.Worst] -NoNewline
        Write-Host "$($g.Text)  $(@($g.Tests | Where-Object { $_.Result -eq 'Open' }).Count) of $($g.Tests.Count) tests open"
        foreach ($t in ($g.Tests | Where-Object { $_.Result -ne 'Open' })) {
            Write-Host ('             {0,-8} {1,-10} ' -f $t.Result, (& $ServiceText $t)) -ForegroundColor $color[$t.Result] -NoNewline
            Write-Host "$($t.Purpose)$(if ($t.RuleStatus -ne 'Required') { " (rule status: $($t.RuleStatus))" })"
            if ($t.Result -ne 'Blocked') { Write-Host "                      $($t.Evidence)" -ForegroundColor DarkGray }
        }
    }

    $number = @{}; foreach ($name in $color.Keys) { $number[$name] = @($Tests | Where-Object { $_.Result -eq $name }).Count }
    Write-Host ''
    foreach ($name in 'Open', 'Blocked', 'Check', 'Unknown') { Write-Host "  $name $($number[$name])  " -ForegroundColor $(if ($number[$name]) { $color[$name] } else { 'DarkGray' }) -NoNewline }
    Write-Host ''
    if ($number.Blocked) { Write-Host "  $($number.Blocked) of $($Tests.Count) tests are blocked. The sheet Blocked in the report is for the firewall team." -ForegroundColor Red }
    elseif ($number.Check + $number.Unknown) { Write-Host "  Nothing is found blocked, but $($number.Check + $number.Unknown) of $($Tests.Count) tests need a look. See the reasons above." -ForegroundColor Yellow }
    elseif (-not $Complete) { Write-Host '  Everything that was tested is open, but not everything could be tested. See the warnings.' -ForegroundColor Yellow }
    else { Write-Host "  All OK: all $($Tests.Count) tests are open." -ForegroundColor Green }
}
#endregion

#region ---------- Main ----------
$askInput = -not $WorkbookPath -and -not $EsxHost -and -not $Force
if ($askInput) {
    Write-Host ''
    Write-Host "Firewall port test $ScriptVersion" -ForegroundColor Cyan
    Write-Host '  Tests whether the firewall lets the vSAN traffic through between your ESX hosts and the vSAN witness.'
    Write-Host '  The script logs in to the hosts with SSH, sends test packets and checks whether they arrive at the other side.'
    Write-Host '  Nothing has to listen on a port. Every direction is tested separately.'
    Write-Host ''
    Write-Host '  You need   SSH enabled on the hosts and the witness, and an account for it (usually root).'
    Write-Host '  Safe       It changes no settings, unless you ask for a temporary vSAN port. It first shows a plan, and does nothing until you agree.'
    Write-Host '  Result     Colored results on screen and an Excel report with a list for the firewall team.'
    Write-Host '  Help       Get-Help .\Test-VcfFirewallPorts.ps1 -Detailed shows all parameters.'
}
if (-not (Get-Command New-SSHSession -ErrorAction SilentlyContinue)) { throw 'This script needs the module Posh-SSH. Install it with: Install-Module Posh-SSH -Scope CurrentUser' }
if ($askInput) {
    $answers = Read-TestInput $PSBoundParameters
    $line = [ordered]@{}
    foreach ($name in $PSBoundParameters.Keys) { if ($name -notlike '*Credential' -and -not $answers.Contains($name)) { $line[$name] = $PSBoundParameters[$name] } }
    foreach ($name in $answers.Keys) { $line[$name] = $answers[$name]; Set-Variable -Name $name -Value $answers[$name] }
    Write-Host ''
    Write-Host 'Command line for next time:' -ForegroundColor Cyan
    Write-Host "  $(Format-CommandLine 'Test-VcfFirewallPorts.ps1' $line)"
    Write-Host ''
}
$warnings = New-Object System.Collections.Generic.List[string]
$nodes = New-Object System.Collections.Generic.List[object]
$Script:Log = New-Object System.Collections.Generic.List[string]

$temporary = $null
if ($TemporaryVsanHost -or $TemporaryVsanAddress -or $TemporaryVsanGateway -or $null -ne $TemporaryVsanVlan -or $TemporaryVsanNic) {
    $temporary = New-TemporaryPortPlan $TemporaryVsanHost $TemporaryVsanAddress $TemporaryVsanGateway $TemporaryVsanVlan $TemporaryVsanNic
    if ($temporary.EsxHost -eq $WitnessHost) { throw 'The temporary vSAN port is for an ESX host, not for the witness.' }
}

$d = $Domain.ToLowerInvariant()
if ($WorkbookPath) {
    # The rules come from the overview, so the numbers are the same as in the overview of this workbook
    Write-Host 'Reading the firewall rules for the workbook' -ForegroundColor Cyan
    $temp = Join-Path ([IO.Path]::GetTempPath()) "vcf-firewall-$([guid]::NewGuid())"
    $options = @{ WorkbookPath = $WorkbookPath; OutputFolder = $temp; IncludeSameSubnet = $IncludeSameSubnet; SharedWitnessTraffic = $SharedWitnessTraffic }
    if ($PSBoundParameters.ContainsKey('CustomRulesPath')) { $options.CustomRulesPath = $CustomRulesPath }
    try { $overview = & (Join-Path $PSScriptRoot 'New-VcfFirewallOverview.ps1') @options 6>$null }
    finally { if (Test-Path -LiteralPath $temp) { Remove-Item -LiteralPath $temp -Recurse -Force } }

    $side = { param($Id) if ($Id -like "ip_${d}_vsan_pool_start*" -or $Id -eq 'esx vsan ip addresses') { 'vsan' } elseif ($Id -like "ip_${d}_esxi_hosts*|$Domain" -or $Id -eq 'esx management ip addresses') { 'management' } elseif ($Id -like "ip_${d}_witness|*" -or $Id -eq 'vsan witness ip address') { 'witness' } }   # the names are used with an address of your own
    $rules = @(for ($i = 0; $i -lt $overview.Rules.Count; $i++) {
            $r = $overview.Rules[$i]; $from = & $side $r.SourceId; $to = & $side $r.DestinationId
            if ('management' -in $from, $to -and 'witness' -notin $from, $to) { continue }   # not vSAN traffic
            if ($from -and $to) { [pscustomobject]@{ Number = $i + 1; From = $from; To = $to; Rule = $r } }
        })
    if (-not $rules.Count) { throw "The overview has no vSAN rules between subnets for the domain $Domain. Is vSAN chosen in the workbook, and is the cluster stretched? For a cluster in one subnet, use -IncludeSameSubnet." }

    $endpoint = { param($Pattern, $Name) ($overview.Endpoints | Where-Object { $_.Id -like $Pattern -or $_.Id -eq $Name } | Select-Object -First 1).Address }
    if (-not $EsxHost) { $EsxHost = @(Expand-Address (& $endpoint "ip_${d}_esxi_hosts*|$Domain" 'esx management ip addresses')) }
    if (-not $EsxHost) { throw 'The workbook has no addresses of ESX hosts. Use -EsxHost.' }
    if (-not $PSBoundParameters.ContainsKey('WitnessHost')) { $WitnessHost = Expand-Address (& $endpoint "ip_${d}_witness|$Domain" 'vsan witness ip address') | Select-Object -First 1 }
    $hasWitnessRules = @($rules | Where-Object { 'witness' -in $_.From, $_.To }).Count -gt 0
    if ($hasWitnessRules -and -not $WitnessHost) { $warnings.Add('The rules of the witness are not tested, because there is no address of the witness. Use -WitnessHost.') }
    if (-not $hasWitnessRules -and $WitnessHost) { $warnings.Add('The workbook has no rules for a witness, so the witness is not tested. Is the stretched cluster set to Include?'); $WitnessHost = '' }
}
else {
    if (-not $EsxHost) { throw 'Give the management addresses of the ESX hosts with -EsxHost, or a workbook with -WorkbookPath.' }
    Write-Host 'Reading the firewall rules from the port list' -ForegroundColor Cyan
    $folder = Join-Path $PSScriptRoot 'firewall'
    $list = [IO.File]::ReadAllText((Join-Path $folder 'vcf-9.1-firewall-rules.json')) | ConvertFrom-Json
    $list.rules = @($list.rules) + @($list.additionalRules | Where-Object { $_ })
    Set-WitnessTraffic $list $SharedWitnessTraffic
    if (-not $PSBoundParameters.ContainsKey('CustomRulesPath')) {
        $CustomRulesPath = Join-Path $folder 'custom-firewall-rules.json'
        if (-not (Test-Path -LiteralPath $CustomRulesPath)) { $CustomRulesPath = '' }
    }
    if ($CustomRulesPath) { foreach ($id in (Merge-CustomRules $list $CustomRulesPath).Unknown) { $warnings.Add("The correction for rule $id is not used, because the port list has no rule with that id.") } }

    # One rule per direction, status, protocol and purpose. The same status as in the overview.
    $names = @{ 'ESX vSAN IP addresses' = 'vsan'; 'ESX Management IP addresses' = 'management'; 'vSAN Witness IP address' = 'witness' }
    $labels = @{ vsan = 'ESX vSAN'; management = 'ESX'; witness = 'vSAN Witness' }
    $found = foreach ($r in $list.rules) {
        if ($r.scope -ne 'network' -or -not $names.ContainsKey($r.source) -or -not $names.ContainsKey($r.destination)) { continue }
        $pair = $names[$r.source], $names[$r.destination]
        if ('management' -in $pair -and 'witness' -notin $pair) { continue }   # not vSAN traffic
        if (-not $WitnessHost -and 'witness' -in $pair) { continue }
        $status = if ($r.condition.when) { 'Decide' } elseif ($r.note) { 'Check' } else { 'Required' }
        foreach ($protocol in $r.protocols) { [pscustomobject]@{ From = $names[$r.source]; To = $names[$r.destination]; Status = $status; Protocol = $protocol; Purpose = $r.purpose; Ports = $r.ports } }
    }
    $number = 0
    $rules = @(foreach ($group in ($found | Group-Object From, To, Status, Protocol, Purpose)) {
            $first = $group.Group[0]; $number++
            [pscustomobject]@{
                Number = $number; From = $first.From; To = $first.To
                Rule   = [pscustomobject]@{
                    Status = $first.Status; Protocol = $first.Protocol; Port = @($group.Group | ForEach-Object { $_.Ports } | Select-Object -Unique) -join ', '; Purpose = $first.Purpose
                    Source = $labels[$first.From]; Destination = $labels[$first.To]; SourceAddress = ''; DestinationAddress = ''
                }
            }
        })
    if (-not $rules.Count) { throw 'The port list has no vSAN rules.' }
}

if ($temporary -and $temporary.EsxHost -notin $EsxHost) { $EsxHost = @($EsxHost) + $temporary.EsxHost }

if (-not (Test-Path -LiteralPath $OutputFolder)) { [void](New-Item -ItemType Directory -Path $OutputFolder) }
$base = Join-Path (Resolve-Path -LiteralPath $OutputFolder).ProviderPath "$(if ($WorkbookPath) { $d } else { 'vsan' })-firewall-test-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
$file = "$base.xlsx"; $i = 1
while ((Test-Path -LiteralPath $file) -or (Test-Path -LiteralPath ($file -replace '\.xlsx$', '.log'))) { $i++; $file = "$base-$i.xlsx" }
$logFile = $file -replace '\.xlsx$', '.log'

if (-not $Credential) { $Credential = Get-Credential -UserName 'root' -Message 'SSH account for the ESX hosts' }
if (-not $Credential) { throw 'An account for SSH is needed.' }
if (-not $WitnessCredential) { $WitnessCredential = $Credential }

try {
    Write-Host 'Reading the hosts' -ForegroundColor Cyan
    foreach ($address in @($EsxHost | Select-Object -Unique) + @($WitnessHost | Where-Object { $_ })) {
        $isWitness = $address -eq $WitnessHost
        $node = [pscustomobject]@{ Address = $address; Name = $address; IsWitness = $isWitness; Version = ''; Connection = $null; Ports = @(); Connections = @(); Firewall = $null; Problem = '' }
        $nodes.Add($node)
        $role = if ($isWitness) { 'the witness' } else { 'ESX host' }
        try { $node.Connection = Connect-EsxHost $address $(if ($isWitness) { $WitnessCredential } else { $Credential }) $role }
        catch { $node.Problem = "No SSH connection: $($_.Exception.Message)" }
        if (-not $node.Connection) {
            if (-not $node.Problem) { $node.Problem = 'No SSH connection.' }
            $warnings.Add("$address`: $($node.Problem)"); Write-Host "  FAILED  $address  $($node.Problem)" -ForegroundColor Red
            continue
        }
        $output = @{}
        foreach ($name in $InventoryCommands.Keys) {
            $read = Read-Remote $node $InventoryCommands[$name] -MayBeEmpty:($name -eq 'Vsan')   # no output from vSAN is a host without vSAN
            $output[$name] = $read.Text
            if (-not $read.Usable) { $warnings.Add("$address`: no usable output from '$($InventoryCommands[$name])'. See the log file.") }
        }
        Read-EsxHost $node $output
        if ($temporary -and $address -eq $temporary.EsxHost) {
            Set-TemporaryPortPlace $temporary $node $output.Interface
            # vSAN will use the management port to the witness. That port is there already.
            if (-not $SharedWitnessTraffic) { foreach ($port in @($node.Ports | Where-Object { $_.Address -eq $address -or $_.Name -eq 'vmk0' } | Select-Object -First 1)) { $port.Types = @('witness') } }
        }
        if (-not @(Get-TrafficPort $node 'vsan').Count) { $node.Problem = 'No vmkernel port with vSAN traffic.'; $warnings.Add("$($node.Name): no vmkernel port with an IPv4 address carries vSAN traffic, so its vSAN rules are not tested.") }
        if (-not $node.Firewall.Readable) { $warnings.Add("$($node.Name): the settings of the ESX firewall could not be read. A packet that does not arrive then gives Unknown, not Blocked.") }
        foreach ($port in ($node.Ports | Where-Object { $_.Types.Count })) { Write-Host '  OK  ' -ForegroundColor Green -NoNewline; Write-Host ('{0}  {1}  {2}  {3}  MTU {4}' -f $node.Name, $port.Name, $port.Address, ($port.Types -join ', '), $port.Mtu) }
        if ($isWitness -and @($node.Ports | Where-Object { $_.Types -contains 'witness' }).Count) { $warnings.Add("$($node.Name): the witness has a vmkernel port with the type 'witness'. That type belongs on the hosts of the cluster; the witness needs 'vsan'.") }
    }

    # Is the address that vSAN uses the one in the firewall request?
    $expected = @{}
    foreach ($r in $rules) { $expected[$r.From] = $r.Rule.SourceAddress -split "`n"; $expected[$r.To] = $r.Rule.DestinationAddress -split "`n" }
    foreach ($node in $nodes) {
        $used = @(if ($node.IsWitness) { @{ List = 'witness'; Traffic = 'vsan'; Text = 'witness' } } else { @{ List = 'vsan'; Traffic = 'vsan'; Text = 'vSAN' }; if ($WitnessHost) { @{ List = 'management'; Traffic = 'witness'; Text = 'management' } } })
        foreach ($use in $used) {
            $ports = @(Get-TrafficPort $node $use.Traffic)
            $separate = @($ports | Where-Object { $_.Types -contains 'witness' }).Count -gt 0
            if ($use.Traffic -eq 'witness' -and $SharedWitnessTraffic) {
                # The vSAN port is already checked
                if ($separate) { $warnings.Add("$($node.Name): $($ports[0].Name) ($($ports[0].Address)) has the traffic type witness, so the witness traffic is not shared with vSAN. The firewall rules of -SharedWitnessTraffic have the wrong address for this host.") }
                continue
            }
            if ($use.Traffic -eq 'witness' -and $ports.Count -and -not $separate) {
                $warnings.Add("$($node.Name): no vmkernel port has the traffic type witness, so $($ports[0].Name) ($($ports[0].Address)) also carries the witness traffic. The firewall rules expect it on the management port, usually vmk0. The test uses $($ports[0].Name), as vSAN does. If this is what you want, use -SharedWitnessTraffic, also for the firewall overview.")
                continue
            }
            foreach ($port in $ports) {
                if ($expected.ContainsKey($use.List) -and (Test-AddressInList $port.Address $expected[$use.List]) -eq $false) {
                    $warnings.Add("$($node.Name): $($port.Name) uses $($port.Address) for $($use.Traffic) traffic. That address is not in the $($use.Text) addresses of the workbook, so it is probably missing in the firewall request too.")
                }
            }
        }
    }

    # One test per rule, direction, vmkernel port, protocol and port
    $tests = New-Object System.Collections.Generic.List[object]; $skipped = @{}; $untestable = @{}
    foreach ($r in $rules) {
        if ('witness' -in $r.From, $r.To -and -not $WitnessHost) { continue }
        $purpose = if ('witness' -in $r.From, $r.To) { 'witness' } else { 'vsan' }
        $sources = @($nodes | Where-Object { $_.IsWitness -eq ($r.From -eq 'witness') }); $targets = @($nodes | Where-Object { $_.IsWitness -eq ($r.To -eq 'witness') })
        $services = foreach ($protocol in ($r.Rule.Protocol -split ', ')) {
            foreach ($port in ($r.Rule.Port -split ', ')) {
                if ($protocol -eq 'ICMP' -and $port -like 'type 8*') { @{ Protocol = 'ICMP'; Port = 0 } }
                elseif ($protocol -in 'TCP', 'UDP' -and $port -match '^\d+$') { @{ Protocol = $protocol; Port = [int]$port } }
                elseif ($port -notlike 'type 0*') { $untestable[$r.Number] = @(@($untestable[$r.Number]) + "$protocol $port" | Where-Object { $_ }) }   # type 0 is the answer to type 8
            }
        }
        foreach ($a in $sources) {
            foreach ($b in $targets) {
                if ($a -eq $b) { continue }
                foreach ($from in (Get-TrafficPort $a $purpose)) {
                    foreach ($to in (Get-TrafficPort $b $purpose)) {
                        if (-not $IncludeSameSubnet -and (Test-SameSubnet $from $to)) { $skipped["$($from.Address)|$($to.Address)"] = $true; continue }
                        foreach ($service in $services) {
                            $size = if ($service.Protocol -eq 'ICMP' -and $from.Mtu -and $to.Mtu) { [math]::Min($from.Mtu, $to.Mtu) - 28 } else { 0 }
                            $tests.Add([pscustomobject]@{
                                    From = $from; To = $to; Protocol = $service.Protocol; Port = $service.Port; Size = $size; Rule = $r.Number; RuleStatus = $r.Rule.Status; Purpose = $r.Rule.Purpose
                                    Sent = $false; Left = 0; Arrived = 0; Captured = $false; Accepted = 0; AcceptLeft = 0; Refused = 0; AtSwitch = $false; SwitchCaptured = $false; Answer = ''; SizeAnswer = ''; Result = ''; Evidence = ''
                                })
                        }
                    }
                }
            }
        }
    }
    $pairs = @($tests | Group-Object { "$($_.From.Address)|$($_.To.Address)" })
    $serviceText = { param($t) if ($t.Protocol -eq 'ICMP') { 'ping' } else { "$($t.Protocol) $($t.Port)" } }

    Write-Host ''
    Write-Host 'Plan' -ForegroundColor Cyan
    foreach ($group in $pairs) { $t = $group.Group[0]; Write-Host "  $($t.From.Node.Name) $($t.From.Name) $($t.From.Address) -> $($t.To.Node.Name) $($t.To.Name) $($t.To.Address)"; Write-Host "      $(@($group.Group | ForEach-Object { & $serviceText $_ }) -join ', ')" -ForegroundColor DarkGray }
    if ($skipped.Count) { Write-Host "  $($skipped.Count) pairs of addresses in one subnet are left out." }
    foreach ($w in $warnings) { Write-Host "  [WARN] $w" -ForegroundColor Yellow }
    $rounds = 1 + ($pairs | Group-Object { $_.Name.Split('|')[0] } | Measure-Object Count -Maximum).Maximum
    Write-Host "  $($tests.Count) tests, at most $([math]::Ceiling(($ListenSeconds + ($rounds - 1) * ($RoundSeconds + 2)) / 60)) minute(s)."

    if ($temporary -and -not $temporary.Node) { throw "$($temporary.EsxHost) could not be reached, so there is no temporary vSAN port. $(@($warnings) -join ' ')" }
    $testSeconds = $ListenSeconds + ($rounds - 1) * ($RoundSeconds + 2)
    $uses = $temporary -and @($tests | Where-Object { $temporary.Vmk -in @($_.From, $_.To | Where-Object { $_.Node -eq $temporary.Node } | ForEach-Object { $_.Name }) }).Count
    if ($uses) {
        $seconds = 300 + 2 * $testSeconds
        Write-Host ''
        Write-Host "  This test changes $($temporary.Node.Name) for a moment:" -ForegroundColor Yellow
        Write-Host "    Makes    $($temporary.Vmk) with $($temporary.Address), gateway $($temporary.Gateway), VLAN $($temporary.Vlan), MTU $($temporary.Mtu), on $(if ($temporary.OwnSwitch) { "a temporary switch with $($temporary.Nic)" } else { $temporary.Switch })"
        Write-Host '    Removes  all of it after the test. If the connection is lost, the host does that itself within' "$([math]::Ceiling($seconds / 60)) minutes."
        Write-Host "    Needs    $($temporary.Address) to be free. The script can check that only in part."
        if (-not (Test-EsxFirewall $temporary.Node.Firewall 'Outbound' 'TCP' 2233 $temporary.Gateway)) { Write-Host '    Note     The ESX firewall of this host does not let vSAN traffic out yet, so tests from this host can give Unknown.' -ForegroundColor Yellow }
    }
    elseif ($temporary) { Write-Host '  No test needs the temporary vSAN port, so it is not made.' -ForegroundColor Yellow }

    $run = $tests.Count -gt 0 -and -not $PlanOnly
    if (-not $tests.Count) { Write-Host "  There is nothing to test between these hosts.$(if ($skipped.Count) { ' Use -IncludeSameSubnet to test within a subnet.' })" -ForegroundColor Yellow }
    elseif ($run -and -not $Force) { $run = (Read-Host $(if ($uses) { "This is the plan. Make the temporary port on $($temporary.Node.Name), capture traffic and send the test packets? (y/N)" } else { 'This is the plan. Capture traffic and send the test packets? (y/N)' })) -match '^\s*(y|yes)\s*$' }
    if (-not $run) { Write-Host "  Nothing is sent. Log: $logFile"; return [pscustomobject]@{ File = $null; Log = $logFile; Tests = $tests.ToArray(); Hosts = $nodes.ToArray(); Warnings = $warnings.ToArray() } }

    if ($uses) {
        Write-Host ''
        Write-Host "Making the temporary port on $($temporary.Node.Name)" -ForegroundColor Cyan
        foreach ($port in @($nodes | Where-Object { $_ -ne $temporary.Node -and -not $_.IsWitness } | ForEach-Object { Get-TrafficPort $_ 'vsan' })) {
            $answer = Receive-Remote (Start-Remote $port.Node "vmkping -I $($port.Name) -c 2 -W 1 $($temporary.Address) 2>&1" 30)
            if ($answer -match '[1-9]\d* packets received') { throw "$($temporary.Address) already answers a ping from $($port.Node.Name), so it is in use. Nothing is made. Choose a free address." }
        }
        New-TemporaryPort $temporary $seconds
        Write-Host '  OK  ' -ForegroundColor Green -NoNewline; Write-Host "$($temporary.Vmk) reaches its gateway $($temporary.Gateway)"
    }

    Write-Host ''
    Write-Host "Listening to normal traffic for $ListenSeconds seconds" -ForegroundColor Cyan
    Invoke-Capture $tests $ListenSeconds
    foreach ($t in $tests) { Resolve-Test $t }
    Write-Host "  $(@($tests | Where-Object { $_.Result }).Count) of $($tests.Count) tests are answered by normal traffic."

    # In each round every source tests one destination, so a round is short and the destinations are spread
    $round = 0
    while ($true) {
        $open = @($tests | Where-Object { -not $_.Result })
        if (-not $open.Count) { break }
        if ($uses -and (Get-Date).AddSeconds($RoundSeconds + 45) -gt $temporary.Until) {
            # The host removes the port soon. Packets would then be lost for another reason than a firewall.
            foreach ($t in $open) { Set-Result $t 'Unknown' 'Not tested, because the time for the temporary vSAN port is over.' }
            break
        }
        $round++
        Write-Host "Test round $round, $($open.Count) tests to go" -ForegroundColor Cyan
        $index = 0
        $batch = @(foreach ($source in ($open | Group-Object { "$($_.From.Node.Address)|$($_.From.Name)" })) {
                $targets = @($source.Group | Group-Object { $_.To.Address })
                $targets[($round + $index++) % $targets.Count].Group
            })
        Invoke-Capture $batch $RoundSeconds -Send
        foreach ($t in $batch) { Resolve-Test $t; if (-not $t.Result) { Set-Result $t 'Unknown' 'The test gave no usable answer.' } }
    }
}
finally {
    if ($temporary) { Remove-TemporaryPort $temporary }
    foreach ($node in $nodes) { if ($node.Connection) { try { [void](Remove-SSHSession -SSHSession $node.Connection) } catch { Write-Verbose "Closing SSH: $($_.Exception.Message)" } } }
    if ($Script:Log.Count) { [IO.File]::WriteAllLines($logFile, $Script:Log.ToArray()) }
}
#endregion

#region ---------- Report ----------
if ($temporary -and $temporary.Created -and -not $temporary.Removed) { $warnings.Add("The temporary port $($temporary.Name) on $($temporary.Node.Name) could not be removed. Check that it is gone: $(Get-TemporaryPortRemoval $temporary.Name $temporary.Switch $temporary.OwnSwitch)") }
$style = @{ Open = 5; Blocked = 7; Check = 6; Unknown = 6; 'Not tested' = 6 }
$rank = @{ Blocked = 0; Check = 1; Unknown = 2; Open = 3 }
$sorted = @($tests | Sort-Object { $rank[$_.Result] }, { $_.RuleStatus -ne 'Required' }, Rule, { $_.From.Node.Name }, { $_.To.Node.Name }, Port)
$portText = { param($t) if ($t.Protocol -eq 'ICMP') { 'type 8 (ping)' } else { $t.Port } }

$resultRows = New-Object System.Collections.Generic.List[object]
$resultRows.Add(@('Result', 'Rule No.', 'Rule status', 'Source host', 'Source vmk', 'Source address', 'Destination host', 'Destination vmk', 'Destination address', 'Protocol', 'Port', 'Evidence', 'Purpose'))
foreach ($t in $sorted) { $resultRows.Add(@(@{ Text = $t.Result; Style = $style[$t.Result] }, [int]$t.Rule, $t.RuleStatus, $t.From.Node.Name, $t.From.Name, $t.From.Address, $t.To.Node.Name, $t.To.Name, $t.To.Address, $t.Protocol, (& $portText $t), $t.Evidence, $t.Purpose)) }

$blockedRows = New-Object System.Collections.Generic.List[object]
$blockedRows.Add(@('Source address', 'Destination address', 'Protocol', 'Port', 'Rule No.', 'Rule status', 'Purpose', 'Change Request'))
foreach ($t in ($sorted | Where-Object { $_.Result -eq 'Blocked' })) { $blockedRows.Add(@($t.From.Address, $t.To.Address, $t.Protocol, (& $portText $t), [int]$t.Rule, $t.RuleStatus, $t.Purpose, '')) }

$ruleRows = New-Object System.Collections.Generic.List[object]
$ruleRows.Add(@('Rule No.', 'Rule status', 'Source', 'Destination', 'Protocol', 'Port', 'Result', 'Open', 'Blocked', 'Check', 'Unknown', 'Not tested'))
$ruleResults = foreach ($r in $rules) {
    $mine = @($tests | Where-Object { $_.Rule -eq $r.Number })
    $n = @{}; foreach ($name in $rank.Keys) { $n[$name] = @($mine | Where-Object { $_.Result -eq $name }).Count }
    $result = if (-not $mine.Count) { 'Not tested' } else { 'Blocked', 'Check', 'Unknown', 'Open' | Where-Object { $n[$_] } | Select-Object -First 1 }
    $ruleRows.Add(@([int]$r.Number, $r.Rule.Status, $r.Rule.Source, $r.Rule.Destination, $r.Rule.Protocol, $r.Rule.Port, @{ Text = $result; Style = $style[$result] }, [int]$n.Open, [int]$n.Blocked, [int]$n.Check, [int]$n.Unknown, $(if (-not $mine.Count) { 'All' } else { @($untestable[$r.Number]) -join ', ' })))
    [pscustomobject]@{ Number = $r.Number; Status = $r.Rule.Status; Result = $result; NotTested = @($untestable[$r.Number] | Where-Object { $_ }) }
}

$hostRows = New-Object System.Collections.Generic.List[object]
$hostRows.Add(@('Host', 'SSH address', 'Role', 'ESX version', 'vmk', 'Address', 'Netmask', 'MTU', 'vSAN traffic type', 'Problem'))
foreach ($node in $nodes) {
    $role = if ($node.IsWitness) { 'Witness' } else { 'ESX host' }
    if (-not $node.Ports.Count) { $hostRows.Add(@($node.Name, $node.Address, $role, $node.Version, '', '', '', '', '', $node.Problem)) }
    foreach ($port in $node.Ports) { $hostRows.Add(@($node.Name, $node.Address, $role, $node.Version, $port.Name, $port.Address, $port.Netmask, "$($port.Mtu)", "$($port.Types -join ', ')$(if ($temporary -and $node -eq $temporary.Node -and $port.Types.Count) { if ($port.Name -eq $temporary.Vmk) { ' (temporary port)' } else { ' (expected)' } })", $node.Problem)) }
}

$count = @{}; foreach ($name in $rank.Keys) { $count[$name] = @($tests | Where-Object { $_.Result -eq $name }).Count }
$summary = New-Object System.Collections.Generic.List[object]
$summary.Add(@(@{ Text = 'Test of the vSAN firewall rules'; Style = 3 }))
$summary.Add(@('Workbook', $(if ($WorkbookPath) { Split-Path $WorkbookPath -Leaf } else { 'None' })))
if ($WorkbookPath) { $summary.Add(@('Domain', $Domain)) }
$summary.Add(@('Tested', "$(Get-Date -Format 'yyyy-MM-dd HH:mm') (Test-VcfFirewallPorts.ps1 $ScriptVersion)"))
if ($uses) { $summary.Add(@('Temporary vSAN port', "$($temporary.Vmk) of $($temporary.Node.Name), $($temporary.Address), VLAN $($temporary.Vlan), MTU $($temporary.Mtu). $(if ($temporary.Removed) { 'Removed after the test.' } else { 'NOT removed, see Warnings.' })")) }
$summary.Add(@('Log with the output of the hosts', (Split-Path $logFile -Leaf)))
$summary.Add(@())
$summary.Add(@(, @{ Text = 'Results'; Style = 4 }))
foreach ($line in @(
        , @('Open', 'The packet reached the destination, or there is a connection. The ESX firewall of the destination can still drop it; see Evidence.')
        , @('Blocked', 'The packet left the source and did not reach the destination. See the sheet Blocked.')
        , @('Check', 'The packet arrived but the expected answer did not, or large packets do not get through. See Evidence.')
        , @('Unknown', 'The test cannot tell. See Evidence.'))) { $summary.Add(@(@{ Text = $line[0]; Style = $style[$line[0]] }, [int]$count[$line[0]], $line[1])) }
$summary.Add(@('Rules not tested', [int]@($ruleResults | Where-Object { $_.Result -eq 'Not tested' }).Count, 'See the sheet Rules.'))
$summary.Add(@('Left out: same subnet', [int]$skipped.Count, 'Pairs of addresses in one subnet. No firewall sees that traffic.'))
$summary.Add(@())
$summary.Add(@(, @{ Text = 'Warnings'; Style = 4 }))
if ($warnings.Count) { foreach ($w in $warnings) { $summary.Add(@($w)) } } else { $summary.Add(@('None')) }
$summary.Add(@())
$summary.Add(@(, @{ Text = 'How to read this report'; Style = 4 }))
foreach ($text in @(
        $(if ($WorkbookPath) { 'Rule No. is the number in the overview of New-VcfFirewallOverview.ps1 for the same workbook and rules.' } else { 'Rule No. is the number on the sheet Rules of this report. There was no workbook, so the addresses are not compared with the planned ones.' })
        'Blocked with rule status Check: the sources disagree on whether this port is needed. It does not have to be a problem.'
        'The test shows what happens with one packet at one moment. It does not test load, timeouts or other firewalls after a failover.'
        'When an address is translated (NAT) between the hosts, the packet is not recognised and the result is Blocked.'
        'ICMP error messages (types 3 and 11) are not tested.')) { $summary.Add(@($text)) }

Write-Xlsx $file @(
    @{ Name = 'Summary'; Rows = $summary; Widths = 34, 14, 100 }
    @{ Name = 'Blocked'; HeaderRow = $true; Rows = $blockedRows; Widths = 20, 20, 10, 14, 10, 12, 40, 27 }
    @{ Name = 'Results'; HeaderRow = $true; Rows = $resultRows; Widths = 11, 9, 12, 30, 10, 16, 30, 11, 16, 10, 14, 70, 36 }
    @{ Name = 'Rules'; HeaderRow = $true; Rows = $ruleRows; Widths = 9, 12, 20, 20, 10, 24, 12, 8, 9, 8, 10, 30 }
    @{ Name = 'Hosts'; HeaderRow = $true; Rows = $hostRows; Widths = 34, 18, 12, 12, 8, 16, 16, 8, 18, 60 }
)

Write-TestResult $sorted $serviceText (-not $warnings.Count -and -not @($ruleResults | Where-Object { $_.Result -eq 'Not tested' }).Count)
foreach ($w in $warnings) { Write-Host "  [WARN] $w" -ForegroundColor Yellow }
Write-Host ''
Write-Host "  Report  $file"
Write-Host "  Log     $logFile"
[pscustomobject]@{ File = $file; Log = $logFile; Tests = $sorted; Rules = @($ruleResults); Hosts = $nodes.ToArray(); Warnings = $warnings.ToArray() }
#endregion
