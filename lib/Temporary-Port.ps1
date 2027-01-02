# A temporary vmkernel port in the vSAN VLAN, on an ESX host that has no vSAN yet. Used by Test-VcfFirewallPorts.ps1.
# Needs Esx-Ssh.ps1. Everything it makes on the host has one unique name, and is removed by that name only. A vmkernel
# port that something else makes meanwhile, with the same vmk number, is therefore never touched.

$TemporaryPrefix = 'vcf-test-'

function New-TemporaryPortPlan([string]$EsxHost, [string]$Address, [string]$Gateway, $Vlan, [string]$Nic) {
    # Checks the input before anything connects.
    foreach ($item in @{ Name = '-TemporaryVsanHost'; Value = $EsxHost }, @{ Name = '-TemporaryVsanAddress'; Value = $Address }, @{ Name = '-TemporaryVsanGateway'; Value = $Gateway }, @{ Name = '-TemporaryVsanVlan'; Value = "$Vlan" }) {
        if (-not $item.Value) { throw "The temporary vSAN port needs $($item.Name) too." }
    }
    $ip = $null; $length = 0
    if ($Address -match '^\s*([\d.]+)/(\d{1,2})\s*$') { $length = [int]$Matches[2]; $ip = ConvertTo-IPNumber $Matches[1] }
    if ($null -eq $ip -or $length -lt 8 -or $length -gt 30) { throw "-TemporaryVsanAddress is an address with the length of its subnet, such as 198.51.100.74/26. Not: $Address" }
    $router = ConvertTo-IPNumber $Gateway
    if ($null -eq $router) { throw "-TemporaryVsanGateway is not an IPv4 address: $Gateway" }
    $size = [int64][math]::Pow(2, 32 - $length); $first = $ip - $ip % $size; $last = $first + $size - 1
    if ($ip -in $first, $last) { throw "$Address is the first or last address of its subnet, so a host cannot use it." }
    if ($router -le $first -or $router -ge $last) { throw "The gateway $Gateway is not in the subnet of $Address." }
    if ($router -eq $ip) { throw 'The temporary vSAN port and its gateway have the same address.' }
    if ($Nic -and $Nic -notmatch '^vmnic\d+$') { throw "-TemporaryVsanNic is a name such as vmnic2. Not: $Nic" }
    return [pscustomobject]@{
        EsxHost = $EsxHost.Trim(); Address = ConvertTo-IPText $ip; Netmask = ConvertTo-IPText ([int64][math]::Pow(2, 32) - $size); Gateway = ConvertTo-IPText $router; Vlan = [int]$Vlan; Nic = $Nic
        Name = $TemporaryPrefix + [guid]::NewGuid().ToString('N').Substring(0, 6)
        Node = $null; Vmk = ''; Switch = ''; Mtu = 1500; OwnSwitch = [bool]$Nic; Watchdog = $null; Until = $null; Created = $false; Removed = $false
    }
}

function ConvertFrom-EsxBlock([string]$Text) {
    # Blocks of "   Name: value" lines, as esxcli gives them for interfaces and switches
    $block = $null
    foreach ($line in ($Text -split "`r?`n")) {
        if ($line -match '^\S') { if ($block) { [pscustomobject]$block }; $block = [ordered]@{ Name = $line.Trim() } }
        elseif ($block -and $line -match '^\s+([^:]+):\s*(.*?)\s*$') { $block[$Matches[1]] = $Matches[2] }
    }
    if ($block) { [pscustomobject]$block }
}

function Set-TemporaryPortPlace($Plan, $EsxNode, [string]$InterfaceText) {
    # Chooses the switch and the vmk number. Only reads from the host. Stops when the host is not suitable.
    $Plan.Node = $EsxNode
    if (@($EsxNode.Ports | Where-Object { $_.Types -contains 'vsan' }).Count) { throw "$($EsxNode.Name) already has a vmkernel port for vSAN, so it needs no temporary port. Run the test without -TemporaryVsanHost." }
    $interfaces = @(ConvertFrom-EsxBlock $InterfaceText)
    $switches = @(ConvertFrom-EsxBlock (Read-Remote $EsxNode 'esxcli network vswitch standard list' -MayBeEmpty).Text)
    if (-not $interfaces.Count) { throw "The vmkernel ports of $($EsxNode.Name) could not be read, so no temporary port is made." }
    $old = @($switches | ForEach-Object { "$($_.Portgroups)" -split ',\s*' } | Where-Object { $_ -like "$TemporaryPrefix*" })
    if ($old.Count) {
        $switch = @($switches | Where-Object { "$($_.Portgroups)" -match [regex]::Escape($old[0]) })[0].Name
        throw "$($EsxNode.Name) still has the temporary port $($old[0]), of an earlier or another test. It is removed by itself after some time. To do it now: $(Get-TemporaryPortRemoval $old[0] $switch ($switch -eq $old[0]))"
    }

    if ($Plan.OwnSwitch) {
        $user = @($switches | Where-Object { ("$($_.Uplinks)" -split ',\s*') -contains $Plan.Nic })
        if ($user.Count) { throw "$($Plan.Nic) of $($EsxNode.Name) is in use by $($user[0].Name). Without -TemporaryVsanNic the test uses the switch of the management port." }
        $nics = (Read-Remote $EsxNode 'esxcli network nic list').Text
        $line = @($nics -split "`r?`n" | Where-Object { $_ -match "^$($Plan.Nic)\s" })
        if (-not $line.Count) { throw "$($EsxNode.Name) has no network card $($Plan.Nic)." }
        if ($line[0] -notmatch '\sUp\s+Up\s') { throw "$($Plan.Nic) of $($EsxNode.Name) has no link." }
        # The list above has no distributed switches
        $distributed = (Read-Remote $EsxNode 'esxcli network vswitch dvs vmware list' -MayBeEmpty)
        if (-not $distributed.Usable) { throw "The distributed switches of $($EsxNode.Name) could not be read, so it is not certain that $($Plan.Nic) is free." }
        if ($distributed.Text -match "(?m)^\s*Uplinks:.*\b$($Plan.Nic)\b") { throw "$($Plan.Nic) of $($EsxNode.Name) is in use by a distributed switch." }
        $Plan.Switch = $Plan.Name
    }
    else {
        $management = @($EsxNode.Ports | Where-Object { $_.Address -eq $EsxNode.Address } | ForEach-Object { $_.Name }) + 'vmk0' | Select-Object -First 1
        $portset = "$(@($interfaces | Where-Object { $_.Name -eq $management })[0].Portset)"
        $switch = @($switches | Where-Object { $_.Name -eq $portset })
        if (-not $switch.Count) { throw "The management port $management of $($EsxNode.Name) is not on a standard switch. Use -TemporaryVsanNic with a network card that is free and has the vSAN VLAN." }
        if ($switch[0].Name -notmatch '^[\w .-]+$') { throw "The name of the switch $($switch[0].Name) has characters that this script does not use in a command." }
        if (-not "$($switch[0].Uplinks)") { throw "The switch $($switch[0].Name) of $($EsxNode.Name) has no network card." }
        $Plan.Switch = $switch[0].Name
        if ("$($switch[0].MTU)" -match '^\d+$') { $Plan.Mtu = [int]$switch[0].MTU }
    }
    $number = 1; while ($interfaces.Name -contains "vmk$number") { $number++ }
    $Plan.Vmk = "vmk$number"
    $EsxNode.Ports = @($EsxNode.Ports) + [pscustomobject]@{ Node = $EsxNode; Name = $Plan.Vmk; Address = $Plan.Address; Netmask = $Plan.Netmask; Mtu = $Plan.Mtu; Types = @('vsan') }
}

function Get-TemporaryPortRemoval([string]$Name, [string]$Switch, [bool]$OwnSwitch) {
    $commands = @("esxcli network ip interface remove -p $Name", "esxcli network vswitch standard portgroup remove -p $Name -v '$Switch'")
    if ($OwnSwitch) { $commands += "esxcli network vswitch standard remove -v $Name" }
    return $commands -join '; '
}
function Get-WatchdogCommand([string]$Name, [string]$Removal, [int]$Seconds) {
    # Runs on the host and removes the port after the given time, also when this computer loses the connection. It ends by
    # itself when the port is gone. An error of esxcli does not count as gone, because the list then has no header.
    $rounds = [math]::Max(1, [math]::Ceiling(($Seconds - 30) / 5))
    return "trap '' HUP; exec >/dev/null 2>&1; sleep 30; i=0; while [ `$i -lt $rounds ]; do l=`$(esxcli network vswitch standard portgroup list); echo ""`$l"" | grep -q -e '^----' && ! echo ""`$l"" | grep -q -e '^$Name ' && exit 0; sleep 5; i=`$((i+1)); done; $Removal"
}

function New-TemporaryPort($Plan, [int]$Seconds) {
    # Makes the port and checks that it reaches its gateway. Without that check a VLAN that is missing on the network card
    # would look like a firewall that blocks everything. The caller always calls Remove-TemporaryPort afterwards.
    $node = $Plan.Node; $name = $Plan.Name
    $Plan.Created = $true
    $Plan.Until = (Get-Date).AddSeconds($Seconds)
    $Plan.Watchdog = Start-Remote $node (Get-WatchdogCommand $name (Get-TemporaryPortRemoval $name $Plan.Switch $Plan.OwnSwitch) $Seconds) ($Seconds + 60)
    $commands = @(
        if ($Plan.OwnSwitch) { "esxcli network vswitch standard add -v $name"; "esxcli network vswitch standard uplink add -u $($Plan.Nic) -v $name" }
        "esxcli network vswitch standard portgroup add -p $name -v '$($Plan.Switch)'"
        "esxcli network vswitch standard portgroup set -p $name -v $($Plan.Vlan)"
        "esxcli network ip interface add -i $($Plan.Vmk) -p $name -m $($Plan.Mtu)"
        "esxcli network ip interface ipv4 set -i $($Plan.Vmk) -t static -I $($Plan.Address) -N $($Plan.Netmask) -g $($Plan.Gateway)"
    )
    foreach ($command in $commands) {
        $text = (Receive-Remote (Start-Remote $node $command 60)).Trim()
        if ($text) { throw "The temporary port could not be made. $($node.Name) says: $text" }
    }
    $addresses = (Read-Remote $node 'esxcli network ip interface ipv4 address list').Text
    $groups = (Read-Remote $node 'esxcli network vswitch standard portgroup list').Text
    if ($addresses -notmatch "(?m)^$($Plan.Vmk)\s+$([regex]::Escape($Plan.Address))\s" -or $groups -notmatch "(?m)^$name\s.*\s$($Plan.Vlan)\s*$") { throw "The temporary port on $($node.Name) is not as it should be. See the log file." }

    # A network card that was not in use can need half a minute before the physical switch forwards
    foreach ($attempt in 1..8) {
        [void](Receive-Remote (Start-Remote $node "vmkping -I $($Plan.Vmk) -c 2 -W 1 $($Plan.Gateway) 2>&1" 30))
        $neighbors = (Read-Remote $node 'esxcli network ip neighbor list' -MayBeEmpty).Text
        if ($neighbors -match "(?m)^$([regex]::Escape($Plan.Gateway))\s+([0-9a-f]{2}:){5}[0-9a-f]{2}\s+$($Plan.Vmk)\s") { return }
        Start-Sleep -Seconds 4
    }
    throw "The temporary port on $($node.Name) does not find its gateway $($Plan.Gateway) in VLAN $($Plan.Vlan). Is that VLAN allowed on the switch port of $(if ($Plan.Nic) { $Plan.Nic } else { "the network card of $($Plan.Switch)" })? When vSAN uses another network card, give it with -TemporaryVsanNic."
}

function Remove-TemporaryPort($Plan) {
    # Removes everything with the name of the plan, and reads the host again to be sure.
    if (-not $Plan.Created -or $Plan.Removed) { return }
    $removal = Get-TemporaryPortRemoval $Plan.Name $Plan.Switch $Plan.OwnSwitch
    foreach ($attempt in 1..3) {
        try {
            [void](Receive-Remote (Start-Remote $Plan.Node $removal 60))
            $left = foreach ($command in 'esxcli network ip interface list', 'esxcli network vswitch standard list') {
                $read = Read-Remote $Plan.Node $command -MayBeEmpty:($command -like '*vswitch*' -and $Plan.OwnSwitch)
                if (-not $read.Usable) { "no answer to $command" } elseif ($read.Text -match [regex]::Escape($Plan.Name)) { $command }
            }
            if (-not @($left).Count) { $Plan.Removed = $true; break }
        }
        catch { $Script:Log.Add("Removing the temporary port: $($_.Exception.Message)") }
    }
    if ($Plan.Removed) { Write-Host "  The temporary port on $($Plan.Node.Name) is removed." -ForegroundColor Green }
    else {
        Write-Host "  The temporary port on $($Plan.Node.Name) could not be removed." -ForegroundColor Red
        Write-Host "  The host tries it again itself at about $($Plan.Until.ToString('HH:mm')). To do it now, run this on the host:"
        Write-Host "  $removal"
    }
    if ($Plan.Watchdog) { try { $Plan.Watchdog.Ssh.Dispose() } catch { Write-Verbose "Watchdog: $($_.Exception.Message)" } }
}
