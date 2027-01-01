# Builds the micro-segmentation rules for the VCF management VMs, and the JSON for the NSX Policy API (PATCH /policy/api/v1/infra).
# Used by New-VcfFirewallOverview.ps1, which has Resolve-Endpoint, Test-Product, Join-Unique and Get-PortOrder.

# The management VMs that the Distributed Firewall can filter. NSX Manager and the Edge nodes are not here: NSX always
# excludes them. Names are the endpoints of the port list that are this component. Fleet: placed on the NSX segment in the design
# of Broadcom with an overlay segment, and deployed after bring-up. Services: run on the nodes of the VCF management services, so
# their traffic can come from any address of the node pool.
$NsxComponents = @(
    @{ Id = 'sddc-manager'; Name = 'SDDC Manager'; Product = 'products_sddc_manager'; Names = 'SDDC Manager Management IP address', 'SDDC Manager IP address' }
    @{ Id = 'vcenter'; Name = 'vCenter Server'; Product = 'products_vcenter'; PerDomain = $true; Names = 'vCenter Server Management IP address', 'vCenter Server', 'vCenter', 'Local vCenter Server' }
    @{ Id = 'cloud-proxy'; Name = 'VCF Operations Cloud Proxy'; Product = 'products_vcf_operations'; Names = 'VCF Operations Cloud Proxy', 'Cloud Proxy', 'Log Assist Worker (Unified Cloud Proxy)' }
    @{ Id = 'management-services'; Name = 'VCF Management Services'; Product = 'products_vcf_ms'; Names = 'VCF Management Services Platform IP addresses', 'VMSP Cluster', 'VMSP Platform', 'VMSP/Kubernetes', 'VCF Salt Master', 'VCF Salt RaaS'
        Services = @(
            @{ Product = 'products_vcf_operations'; Names = , 'VCF Operations Fleet Manager Management IP address' }
            @{ Product = 'products_vcf_vidb'; Names = , 'VCF Identity Broker' }
            @{ Product = 'products_vcf_ops_logs'; Names = 'VCF Operations for Logs Management IP address', 'VCF Operations for Logs', 'VCF Operations for Logs (and CPLF)', 'VCF Operations for Logs CPLF' }) }
    @{ Id = 'operations'; Name = 'VCF Operations'; Product = 'products_vcf_operations'; Fleet = $true; Names = 'VCF Operations Cluster Nodes', 'VCF Operations', 'VCF Operations Management IP address', 'vROps', 'VCF Operations Cluster (internal)' }
    @{ Id = 'license-server'; Name = 'License Server'; Product = 'products_vcf_operations'; Fleet = $true; Names = , 'License Server Management IP address' }
    @{ Id = 'automation'; Name = 'VCF Automation'; Product = 'products_vcf_automation'; Fleet = $true; Names = 'VCF Automation Management IP address', 'VCF Automation' }
    @{ Id = 'operations-networks'; Name = 'VCF Operations for Networks'; Product = 'products_vcf_ops_networks'; Fleet = $true; Names = 'VCF Operations for Networks', 'VCF Operations for Networks Management IP address', 'Collector', 'vRNI' }
    @{ Id = 'avi-controller'; Name = 'Avi Controller'; Product = 'products_avi_load_balancer'; PerDomain = $true; Names = , 'Avi Controller' }
    @{ Id = 'hcx-manager'; Name = 'HCX Manager'; Product = 'products_hcx'; PerDomain = $true; Names = 'HCX Manager', 'HCX', 'VCF Operations HCX Management IP address' }
)
# Destinations that many components share. Their rules are in the category Infrastructure, which NSX reads before Application.
$NsxSharedServices = '^(DNS|NTP|SFTP|Syslog|DHCP|Email|SNMP|Microsoft Active Directory)'
$NsxTags = @([ordered]@{ scope = 'vcf-deployment-tool'; tag = 'micro-segmentation' })
$NsxGroupPath = '/infra/domains/default/groups/'

function ConvertTo-NsxId([string]$Text) { return ($Text.ToLowerInvariant() -replace '[^a-z0-9]+', '-').Trim('-') }
function Get-ShortHash([string]$Text) {
    $sha = [System.Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash([Text.Encoding]::UTF8.GetBytes($Text))) -replace '-', '').Substring(0, 8).ToLowerInvariant() } finally { $sha.Dispose() }
}
function Split-NsxAddress([string]$Text) {
    # The IPv4 addresses, ranges and subnets that a group can hold, and the other lines: host names and missing addresses.
    $usable = @(); $other = @()
    foreach ($line in ($Text -split "`n" | Where-Object { $_ } | Select-Object -Unique)) {
        $ok = if ($line -match '/') { $null -ne (ConvertTo-Subnet $line) }
        else { $ends = @($line.Split('-')); $ends.Count -le 2 -and -not @($ends | Where-Object { $null -eq (ConvertTo-IPNumber $_) }).Count }
        if ($ok) { $usable += $line } else { $other += $line }
    }
    return [pscustomobject]@{ Usable = $usable; Other = $other }
}
function New-NsxGroup([string]$Id, [string]$Name, [string]$Address) {
    $split = Split-NsxAddress $Address
    return [pscustomobject]@{ Id = $Id; Name = $Name; Address = $Address; Usable = @($split.Usable); Other = @($split.Other) }
}

function ConvertTo-NsxService([string]$Protocol, [string]$Port) {
    # A service with one port, so that rules can share it. $null when the port list has no number.
    $entry = $null
    if ($Protocol -eq 'ESP') { $entry = [ordered]@{ resource_type = 'IPProtocolServiceEntry'; protocol_number = 50 } }
    elseif ($Protocol -eq 'ICMP') {
        if ($Port -match '^type (\d+) code (\d+)$') { $entry = [ordered]@{ resource_type = 'ICMPTypeServiceEntry'; protocol = 'ICMPv4'; icmp_type = [int]$Matches[1]; icmp_code = [int]$Matches[2] } }
        elseif ($Port -eq 'any') { $entry = [ordered]@{ resource_type = 'ICMPTypeServiceEntry'; protocol = 'ICMPv4' } }
    }
    elseif ($Protocol -in 'TCP', 'UDP' -and $Port -match '^(any|\d+(-\d+)?)$') {
        $entry = [ordered]@{ resource_type = 'L4PortSetServiceEntry'; l4_protocol = $Protocol; destination_ports = @($(if ($Port -eq 'any') { '1-65535' } else { $Port })) }
    }
    if (-not $entry) { return $null }
    $id = if ($Protocol -eq 'ESP') { 'vcf-esp' } else { "vcf-$(ConvertTo-NsxId "$Protocol $Port")" }
    $entry.id = $id; $entry.display_name = $id
    return [pscustomobject]@{ Id = $id; Entry = $entry }
}
function Format-NsxServices($Flows) {
    # TCP 443, 902; UDP 902
    $parts = foreach ($group in ($Flows | Group-Object Protocol | Sort-Object Name)) {
        "$($group.Name) $(@($group.Group | ForEach-Object { $_.Port } | Select-Object -Unique | Sort-Object { Get-PortOrder $_ }, { $_ }) -join ', ')"
    }
    return @($parts) -join '; '
}

function Get-NsxComponents([bool]$TwoSteps) {
    # The components that are deployed, per domain, with their addresses. Map leads from an endpoint to its component.
    $map = @{}
    $list = foreach ($c in $NsxComponents) {
        foreach ($domain in $(if (-not $c.PerDomain) { 'Shared' } elseif ($Script:HasWorkload) { 'Mgmt', 'Wld' } else { 'Mgmt' })) {
            if (-not (Test-Product $c.Product $domain)) { continue }
            $id = if ($c.PerDomain) { "$($c.Id)-$($domain.ToLowerInvariant())" } else { $c.Id }
            $name = if ($c.PerDomain -and $Script:HasWorkload) { "$($c.Name) ($(if ($domain -eq 'Mgmt') { 'management' } else { 'workload' }))" } else { $c.Name }
            $own = Resolve-Endpoint $c.Names[0] $domain $null
            $addresses = @($own.Address -split "`n"); $names = @($c.Names)
            foreach ($service in $c.Services) {
                if (-not (Test-Product $service.Product $domain)) { continue }
                $addresses += (Resolve-Endpoint $service.Names[0] $domain $null).Address -split "`n"
                $names += $service.Names
            }
            $component = [pscustomobject]@{ Id = $id; Name = $name; Step = $(if ($TwoSteps -and $c.Fleet) { 2 } else { 1 }); VCenter = $c.Id -eq 'vcenter'; HasServices = [bool]$c.Services
                Group = New-NsxGroup "vcf-$id" "VCF - $name" (Join-Unique $addresses) }
            foreach ($n in $names) { if ($Script:Rules.endpoints.PSObject.Properties[$n]) { $map[(Resolve-Endpoint $n $domain $null).Id] = $component } }
            $component
        }
    }
    return [pscustomobject]@{ List = @($list); Map = $map }
}

function Get-NsxRules($Entries, $Label, $Components, [string]$Mode, [string]$VCenterMode) {
    # One rule per source, destination, status and condition. A row of the sheet and a rule in the JSON come from the same object.
    $groups = @{}; $pairs = [ordered]@{}; $deploymentOnly = New-Object System.Collections.Generic.HashSet[string]
    foreach ($e in $Entries) {
        $from = $Components.Map[$e.Source.Id]; $to = $Components.Map[$e.Destination.Id]
        if (-not $from -and -not $to) { continue }   # no management VM that NSX can filter
        if ($from -and $from -eq $to) { continue }    # inside a component: one rule below allows that
        if ($e.Deployment) { [void]$deploymentOnly.Add(($e.Domain, $e.Source.Id, $e.Destination.Id, $e.Protocol, $e.Port -join '|')); continue }
        $side = foreach ($x in @($e.Source, $from, $true), @($e.Destination, $to, $false)) {
            $endpoint, $component, $isSource = $x
            # A destination in the VCF management services keeps its own address; as a source it is the whole node pool.
            if ($component -and ($isSource -or -not $component.HasServices -or -not $endpoint.Complete)) { $component.Group; continue }
            $key = "$($endpoint.Id)|$($endpoint.Domain)"
            if (-not $groups.ContainsKey($key)) {
                $name = $Label[$endpoint.Id]
                if ($endpoint.Domain -ne 'Shared') { $name += $(if ($endpoint.Domain -eq 'Mgmt') { ' (management)' } else { ' (workload)' }) }
                $id = "vcf-$(ConvertTo-NsxId $name)"
                if (@($groups.Values | Where-Object { $_.Id -eq $id }).Count -or @($Components.List | Where-Object { $_.Group.Id -eq $id }).Count) { $id += "-$(Get-ShortHash $key)" }
                $groups[$key] = New-NsxGroup $id "VCF - $name" $endpoint.Address
            }
            $groups[$key]
        }
        $pairKey = "$($side[0].Id)|$($side[1].Id)"
        if (-not $pairs.Contains($pairKey)) {
            $step = if (($from -and $from.Step -eq 2) -or ($to -and $to.Step -eq 2)) { 2 } else { 1 }
            $pairs[$pairKey] = [pscustomobject]@{ Source = $side[0]; Destination = $side[1]; Step = $step; Entries = New-Object System.Collections.Generic.List[object] }
        }
        $pairs[$pairKey].Entries.Add($e)
    }

    $list = New-Object System.Collections.Generic.List[object]
    foreach ($pair in $pairs.Values) {
        $base = "$($pair.Source.Id -replace '^vcf-', '')-to-$($pair.Destination.Id -replace '^vcf-', '')"
        $flows = foreach ($flow in ($pair.Entries | Group-Object Protocol, Port)) {
            # A flow is needed as soon as one product needs it without a condition
            $certain = @($flow.Group | Where-Object { -not $_.Open }); $clear = @($certain | Where-Object { -not $_.Remarks })
            $basis = if ($clear.Count) { $clear } elseif ($certain.Count) { $certain } else { $flow.Group }
            [pscustomobject]@{
                Protocol = $flow.Group[0].Protocol; Port = $flow.Group[0].Port; Status = $(if ($clear.Count) { 'Required' } elseif ($certain.Count) { 'Check' } else { 'Decide' })
                Condition = $(if (-not $certain.Count) { Join-Unique ($flow.Group | ForEach-Object { $_.Open } | Sort-Object) "`nOR " }); Basis = $basis
            }
        }
        foreach ($group in ($flows | Group-Object Status, Condition)) {
            $status = $group.Group[0].Status; $condition = $group.Group[0].Condition; $basis = @($group.Group | ForEach-Object { $_.Basis })
            $list.Add([pscustomobject]@{
                    Id = $base + $(if ($status -eq 'Check') { '-check' } elseif ($status -eq 'Decide') { "-if-$(Get-ShortHash $condition)" })
                    Step = $pair.Step; Status = $status; Source = $pair.Source; Destination = $pair.Destination; Flows = @($group.Group); Services = Format-NsxServices $group.Group; Action = 'ALLOW'; Logged = $false
                    Category = $(if ($pair.Destination.Name -replace '^VCF - ' -match $NsxSharedServices) { 'Infrastructure' } else { 'Application' })
                    Condition = $condition; Purpose = Join-Unique ($basis | ForEach-Object { $_.Purpose } | Sort-Object); Remarks = Join-Unique ($basis | ForEach-Object { $_.Remarks }); Last = $null
                })
        }
    }
    foreach ($c in $Components.List) {
        if ($c.Group.Usable.Count -lt 2 -and "$($c.Group.Usable)" -notmatch '[-/]') { continue }
        $list.Add([pscustomobject]@{ Id = "$($c.Id)-internal"; Step = $c.Step; Status = 'Required'; Source = $c.Group; Destination = $c.Group; Flows = @(); Services = 'Any'; Action = 'ALLOW'; Logged = $false; Category = 'Application'
                Condition = ''; Purpose = "Between the nodes of $($c.Name)"; Remarks = ''; Last = $null })
    }

    # The last rules: everything else from and to the management VMs. Only these differ between the two phases.
    $any = [pscustomobject]@{ Id = 'ANY'; Name = 'Any'; Address = 'Any'; Usable = @('ANY'); Other = @() }
    foreach ($last in @(
            @{ Id = 'core'; Name = 'management VMs'; Step = 1; Mode = $Mode; Members = @($Components.List | Where-Object { -not $_.VCenter -and $_.Step -eq 1 }) }
            @{ Id = 'vcenter'; Name = 'vCenter Server'; Step = 1; Mode = $VCenterMode; Members = @($Components.List | Where-Object { $_.VCenter }) }
            @{ Id = 'fleet'; Name = 'fleet components'; Step = 2; Mode = $Mode; Members = @($Components.List | Where-Object { $_.Step -eq 2 }) })) {
        if ($last.Mode -eq 'Exclude' -or -not $last.Members.Count) { continue }
        $group = New-NsxGroup "vcf-segmented-$($last.Id)" "VCF - Segmented $($last.Name)" (Join-Unique ($last.Members | ForEach-Object { $_.Group.Address -split "`n" }))
        $drop = $last.Mode -eq 'Block'
        foreach ($direction in 'from', 'to') {
            $list.Add([pscustomobject]@{ Id = "last-$($last.Id)-$direction"; Step = $last.Step; Status = 'Required'; Source = $(if ($direction -eq 'from') { $group } else { $any }); Destination = $(if ($direction -eq 'from') { $any } else { $group })
                    Flows = @(); Services = 'Any'; Action = $(if ($drop) { 'DROP' } else { 'ALLOW' }); Logged = $true; Category = 'Application'; Condition = ''
                    Purpose = "All other traffic $direction the $($last.Name)"; Remarks = $(if ($drop) { 'Blocked and logged' } else { 'Monitor: allowed and logged. Every hit is traffic that no rule above describes' }); Last = $last.Id })
        }
    }

    foreach ($rule in $list) {
        # What the JSON cannot hold, and why
        $services = @($rule.Flows | ForEach-Object { ConvertTo-NsxService $_.Protocol $_.Port })
        $gaps = @($rule.Source.Other) + @($rule.Destination.Other) | ForEach-Object { if ($_ -match '^(MISSING|TO FILL IN)') { $_ } else { "no IP address: $_" } }
        if ($services.Count -lt $rule.Flows.Count) { $gaps = @($gaps) + 'a port without a number' }
        $possible = $rule.Source.Usable.Count -and $rule.Destination.Usable.Count -and ($services.Count -or -not $rule.Flows.Count)
        $rule | Add-Member -NotePropertyName ServiceObjects -NotePropertyValue $services
        $rule | Add-Member -NotePropertyName Gaps -NotePropertyValue (Join-Unique $gaps)
        $rule | Add-Member -NotePropertyName InJson -NotePropertyValue $(if (-not $possible) { 'No' } elseif (@($gaps).Count) { 'Partly' } elseif ($rule.Status -eq 'Decide') { 'Disabled' } else { 'Yes' })
        $rule | Add-Member -NotePropertyName Enabled -NotePropertyValue ($rule.Status -ne 'Decide')
    }
    $order = @{ core = 1; fleet = 2; vcenter = 3 }
    $sorted = @($list | Sort-Object Step, { if ($_.Last) { $order[$_.Last] } else { 0 } }, { $_.Category -ne 'Infrastructure' }, { @{ Required = 0; Check = 1; Decide = 2 }[$_.Status] }, { $_.Destination.Name }, { $_.Source.Name }, Id)
    return [pscustomobject]@{ Rules = $sorted; DeploymentOnly = $deploymentOnly.Count }
}

function ConvertTo-NsxInfra($Rules, [int]$Step) {
    # The body for PATCH /policy/api/v1/infra of one step: the services, groups and policies that its rules use.
    $use = @($Rules | Where-Object { $_.Step -eq $Step -and $_.InJson -ne 'No' })
    $services = [ordered]@{}; $groups = [ordered]@{}; $policies = [ordered]@{}
    foreach ($rule in $use) {
        foreach ($s in $rule.ServiceObjects) { $services[$s.Id] = $s }
        foreach ($g in $rule.Source, $rule.Destination) { if ($g.Id -ne 'ANY') { $groups[$g.Id] = $g } }
        $id = if ($rule.Last) { "vcf-last-$($rule.Last)" } else { "vcf-step$Step-$($rule.Category.ToLowerInvariant())" }
        if (-not $policies.Contains($id)) { $policies[$id] = New-Object System.Collections.Generic.List[object] }
        $policies[$id].Add($rule)
    }
    $children = @()
    foreach ($s in $services.Values) { $children += [ordered]@{ resource_type = 'ChildService'; Service = [ordered]@{ resource_type = 'Service'; id = $s.Id; display_name = $s.Id; tags = $NsxTags; service_entries = @($s.Entry) } } }
    $domain = @()
    foreach ($g in $groups.Values) {
        $domain += [ordered]@{ resource_type = 'ChildGroup'; Group = [ordered]@{ resource_type = 'Group'; id = $g.Id; display_name = $g.Name; tags = $NsxTags; expression = @([ordered]@{ resource_type = 'IPAddressExpression'; ip_addresses = @($g.Usable) }) } }
    }
    # The policies with the last rules come after all others, also after those of a step that is sent later
    $sequence = @{ 'vcf-step1-application' = 100; 'vcf-step2-application' = 200; 'vcf-last-core' = 900; 'vcf-last-fleet' = 910; 'vcf-last-vcenter' = 920; 'vcf-step1-infrastructure' = 100; 'vcf-step2-infrastructure' = 200 }
    foreach ($id in $policies.Keys) {
        $n = 0
        $nsxRules = foreach ($rule in $policies[$id]) {
            $n += 10
            $paths = foreach ($g in $rule.Source, $rule.Destination) { if ($g.Id -eq 'ANY') { 'ANY' } else { "$NsxGroupPath$($g.Id)" } }
            $notes = Join-Unique @($(if ($rule.Condition) { "Enable when: $($rule.Condition)" }), $rule.Purpose, $rule.Remarks)
            $title = if ($rule.Last) { $rule.Purpose } else { "$($rule.Source.Name) to $($rule.Destination.Name)" -replace 'VCF - ' }
            if ($rule.Status -ne 'Required') { $title += " ($(if ($rule.Condition) { "if: $($rule.Condition -replace '\n', ' ')" } else { 'check' }))" }
            $body = [ordered]@{
                resource_type = 'Rule'; id = $rule.Id; display_name = Limit-Text $title 255; notes = Limit-Text $notes 2000; sequence_number = $n
                source_groups = @($paths[0]); destination_groups = @($paths[1]); services = @(if ($rule.Flows.Count) { $rule.ServiceObjects | ForEach-Object { "/infra/services/$($_.Id)" } } else { 'ANY' })
                profiles = @('ANY'); scope = @('ANY'); action = $rule.Action; direction = 'IN_OUT'; ip_protocol = 'IPV4_IPV6'; logged = $rule.Logged; disabled = -not $rule.Enabled
            }
            if ($rule.Last) { $body.tag = "vcf-last-$($rule.Last)" }
            [ordered]@{ resource_type = 'ChildRule'; Rule = $body }
        }
        $domain += [ordered]@{ resource_type = 'ChildSecurityPolicy'; SecurityPolicy = [ordered]@{
                resource_type = 'SecurityPolicy'; id = $id; display_name = $id; tags = $NsxTags; category = $policies[$id][0].Category; sequence_number = $sequence[$id]; stateful = $true; tcp_strict = $false; children = @($nsxRules)
            } }
    }
    $children += [ordered]@{ resource_type = 'ChildResourceReference'; id = 'default'; target_type = 'Domain'; children = @($domain) }
    return [ordered]@{ resource_type = 'Infra'; children = @($children) }
}
function Limit-Text([string]$Text, [int]$Length) { if ($Text.Length -le $Length) { return $Text }; return $Text.Substring(0, $Length - 3) + '...' }

# The same layout as the JSON files of New-VcfDeploymentSpec.ps1, which also works without the lib folder.
function Format-Json([string]$Json) {
    # Indents compressed JSON with 4 spaces per level. ConvertTo-Json does this differently per version: Windows
    # PowerShell 5.1 aligns nested values with the length of the property name, PowerShell 7 uses 2 spaces.
    $text = New-Object System.Text.StringBuilder
    $level = 0
    # Tokens: a string, an empty object or array, a bracket, comma or colon, or a number / true / false / null
    foreach ($m in [regex]::Matches($Json, '"(?:[^"\\]|\\.)*"|\{\}|\[\]|[{}\[\],:]|[^\s"{}\[\],:]+')) {
        $token = $m.Value
        if ($token -eq '}' -or $token -eq ']') { $level--; [void]$text.AppendLine().Append(' ' * 4 * $level) }
        [void]$text.Append($token)
        if ($token -eq '{' -or $token -eq '[') { $level++; [void]$text.AppendLine().Append(' ' * 4 * $level) }
        elseif ($token -eq ',') { [void]$text.AppendLine().Append(' ' * 4 * $level) }
        elseif ($token -eq ':') { [void]$text.Append(' ') }
    }
    return $text.ToString()
}
function ConvertTo-NsxJson($Object) {
    # Windows PowerShell 5.1 escapes ' < > & as \u0027 \u003c \u003e \u0026. That is valid JSON, but hard to read;
    # write the plain characters instead (an escaped backslash before them is left alone).
    $json = ConvertTo-Json -InputObject $Object -Depth 30 -Compress
    foreach ($pair in @(@('0027', "'"), @('003c', '<'), @('003e', '>'), @('0026', '&'))) {
        $json = [regex]::Replace($json, '(?<!\\)((?:\\\\)*)\\u' + $pair[0], { param($m) $m.Groups[1].Value + $pair[1] }.GetNewClosure(), 'IgnoreCase')
    }
    return Format-Json $json
}
