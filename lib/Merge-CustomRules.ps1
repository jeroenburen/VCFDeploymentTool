# Reads custom-firewall-rules.json. Used by New-VcfFirewallOverview.ps1 and Test-VcfFirewallPorts.ps1.

function Test-Fields($Object, [string[]]$Allowed, [string]$What) {
    # A misspelled field would otherwise be ignored without a word.
    foreach ($name in $Object.PSObject.Properties.Name) { if ($name -notin $Allowed) { throw "$What in the custom rules has an unknown field '$name'. Use: $($Allowed -join ', ')" } }
}
function Merge-CustomRules($Rules, [string]$Path) {
    # Adds the custom file to the port list in memory. Returns the counts and the ids of corrections without a rule.
    $custom = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $Path).ProviderPath) | ConvertFrom-Json
    $ruleFields = 'source', 'destination', 'ports', 'protocols', 'purpose', 'scope', 'condition', 'note'
    Test-Fields $custom @('rules', 'corrections', 'endpoints') 'The top level'
    $endpoints = @(if ($custom.endpoints) { $custom.endpoints.PSObject.Properties })
    foreach ($p in $endpoints) {
        Test-Fields $p.Value @('address', 'type', 'note') "Endpoint '$($p.Name)'"
        $known = $Rules.endpoints.PSObject.Properties[$p.Name]
        $type = if ($p.Value.type) { $p.Value.type } elseif ($known) { $known.Value.type } else { 'external' }
        $entry = [ordered]@{ type = $type; address = @($p.Value.address | Where-Object { $_ }); note = $p.Value.note }
        if ($known -and -not $entry.address.Count) { throw "Endpoint '$($p.Name)' in the custom rules has no address." }
        $Rules.endpoints | Add-Member -NotePropertyName $p.Name -NotePropertyValue ([pscustomobject]$entry) -Force
    }

    $byId = @{}; foreach ($r in $Rules.rules) { $byId[$r.id] = $r }
    $excluded = @{}; $unknown = @()
    $corrections = @($custom.corrections | Where-Object { $_ })
    foreach ($c in $corrections) {
        Test-Fields $c (@('id', 'exclude', 'reason') + $ruleFields) "Correction '$($c.id)'"
        if (-not $c.id) { throw 'A correction in the custom rules has no id.' }
        $rule = $byId[$c.id]
        if (-not $rule) { $unknown += $c.id; continue }
        if ($c.exclude) { $excluded[$c.id] = $true; continue }
        foreach ($p in $c.PSObject.Properties) {
            if ($p.Name -notin $ruleFields) { continue }
            $rule | Add-Member -NotePropertyName $p.Name -NotePropertyValue $p.Value -Force
            # The addresses of the rule belong to the endpoint it had
            if ($p.Name -in 'source', 'destination') { $rule.PSObject.Properties.Remove("$($p.Name)AddressKeys") }
        }
    }

    $n = 0
    $own = @(foreach ($r in @($custom.rules | Where-Object { $_ })) {
            $n++
            Test-Fields $r (@('id', 'product') + $ruleFields) "Rule $n"
            foreach ($field in 'source', 'destination', 'ports', 'protocols') { if (-not @($r.$field | Where-Object { $_ }).Count) { throw "Rule $n in the custom rules has no $field." } }
            [pscustomobject]@{
                id = $(if ($r.id) { $r.id } else { "own-$n" }); product = $(if ($r.product) { $r.product } else { 'Own rule' }); source = $r.source; destination = $r.destination
                ports = @($r.ports); protocols = @($r.protocols); purpose = $r.purpose; scope = $(if ($r.scope) { $r.scope } else { 'network' }); condition = $r.condition; note = $r.note
            }
        })
    $Rules.rules = @($Rules.rules | Where-Object { -not $excluded.ContainsKey($_.id) }) + $own
    foreach ($r in $Rules.rules) {
        foreach ($name in $r.source, $r.destination) { if (-not $Rules.endpoints.PSObject.Properties[$name]) { throw "Endpoint '$name' of rule $($r.id) is not in the port list. Add it to 'endpoints' in the custom rules." } }
        foreach ($key in @($r.condition.allProducts) + @($r.condition.anyProducts)) { if ($key -and -not $Rules.workbook.productKeys.PSObject.Properties[$key]) { throw "Unknown product '$key' in the condition of rule $($r.id)." } }
        foreach ($key in $r.condition.flags) { if (-not $Rules.workbook.flags.PSObject.Properties[$key]) { throw "Unknown flag '$key' in the condition of rule $($r.id)." } }
    }
    return [pscustomobject]@{ Rules = $own.Count; Corrections = $corrections.Count - $unknown.Count; Endpoints = $endpoints.Count; Unknown = $unknown }
}
