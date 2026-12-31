# Used by New-VcfFirewallOverview.ps1 and Test-VcfFirewallPorts.ps1.

function Set-WitnessTraffic($Rules) {
    # VCF separates the witness traffic: a host talks to the vSAN witness from its management address (vmk0), not from
    # its vSAN address. Broadcom's list has the vSAN address. Changed in memory, so an update of the list can compare
    # the file with Broadcom's rules. Call it before Merge-CustomRules, so that your own corrections count.
    $witness = 'vSAN Witness IP address'; $vsan = 'ESX vSAN IP addresses'
    foreach ($r in $Rules.rules) {
        if ($r.source -eq $vsan -and $r.destination -eq $witness) { $r.source = 'ESX Management IP addresses' }
        elseif ($r.source -eq $witness -and $r.destination -eq $vsan) { $r.destination = 'ESX Management IP addresses' }
    }
}
