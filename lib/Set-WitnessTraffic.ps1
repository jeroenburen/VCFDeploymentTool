# Used by New-VcfFirewallOverview.ps1 and Test-VcfFirewallPorts.ps1.

function Set-WitnessTraffic($Rules, [bool]$Shared) {
    # The address that a host uses to the vSAN witness: its management address (vmk0) with witness traffic separation, or
    # its vSAN address when the witness traffic is shared with the vSAN traffic. Broadcom's list has the vSAN address.
    # Changed in memory, so an update of the list can compare the file with Broadcom's rules. Call it before
    # Merge-CustomRules, so that your own corrections count.
    $witness = 'vSAN Witness IP address'; $esx = 'ESX vSAN IP addresses', 'ESX Management IP addresses'
    $use = $esx[[int](-not $Shared)]
    foreach ($r in $Rules.rules) {
        if ($r.source -in $esx -and $r.destination -eq $witness) { $r.source = $use }
        elseif ($r.source -eq $witness -and $r.destination -in $esx) { $r.destination = $use }
    }
}
