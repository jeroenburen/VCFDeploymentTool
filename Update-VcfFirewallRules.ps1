<#
.SYNOPSIS
    Updates the port list in firewall\vcf-9.1-firewall-rules.json with the current list of Broadcom.

.DESCRIPTION
    Downloads the ports for VCF 9.1 from VMware Ports and Protocols (https://ports.broadcom.com), compares them with
    the port list and shows what is added, changed and removed. The file is written only after you confirm.

    What comes from Broadcom is replaced: product, releases, source, destination, ports, protocols and purpose.
    What this project added stays: conditions, scope, notes and the link between endpoints and the workbook.

    Your own rules and corrections do not belong in this file but in firewall\custom-firewall-rules.json, which this
    script never changes. New-VcfFirewallOverview.ps1 reads both. See firewall\README.md.

    Some rules need a look after an update, because Broadcom does not publish when a rule applies:

      - A new rule gets the condition of the existing rules between the same source and destination. If there are
        none, it applies when its product is included.
      - A new source or destination is not linked to the workbook yet.
      - A rule with another source or destination than before keeps its condition, which may no longer be right.

    These rules get a note that starts with 'Review:', which gives them the status Check in the firewall overview.
    Correct the condition in the port list if needed and remove the note.

    The website has no documented API. This script uses the same address as the website itself, without signing in.
    Broadcom can change that. The script then stops and leaves the port list as it is.

    Works in Windows PowerShell 5.1 and PowerShell 7. Extra modules are not needed.

.PARAMETER RulesPath
    The port list. Default: firewall\vcf-9.1-firewall-rules.json next to this script.

.PARAMETER InputPath
    Read a list that was saved with -SavePath, instead of downloading it. For a computer without internet access.

.PARAMETER SavePath
    Only download the list and save it to this file. The port list is not compared or changed.

.PARAMETER CustomRulesPath
    Your own rules and corrections, used only to report corrections that this update affects.
    Default: custom-firewall-rules.json in the same folder as the port list.

.PARAMETER Force
    Also accept a list in which a product or more than a quarter of the rules is missing. Without this switch the
    script stops, because such a list is probably incomplete. The confirmation is still asked.

.EXAMPLE
    .\Update-VcfFirewallRules.ps1

    Shows the differences and asks before it writes.

.EXAMPLE
    .\Update-VcfFirewallRules.ps1 -WhatIf

    Shows the differences and writes nothing.

.EXAMPLE
    .\Update-VcfFirewallRules.ps1 -Confirm:$false

    Shows the differences and writes without asking.

.EXAMPLE
    .\Update-VcfFirewallRules.ps1 -SavePath .\broadcom-ports.json
    .\Update-VcfFirewallRules.ps1 -InputPath .\broadcom-ports.json

    Download on a computer with internet access, update on another one.

.OUTPUTS
    An object with Added, Changed, Removed, Review, Warnings and Written.

.NOTES
    Version 1.0
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High', DefaultParameterSetName = 'Update')]
param(
    [string]$RulesPath,
    [Parameter(ParameterSetName = 'Update')][string]$InputPath,
    [Parameter(ParameterSetName = 'Save', Mandatory)][string]$SavePath,
    [Parameter(ParameterSetName = 'Update')][string]$CustomRulesPath,
    [Parameter(ParameterSetName = 'Update')][switch]$Force
)

$ErrorActionPreference = 'Stop'
$ApiUrl = 'https://ports.esp.spespg1.vmw.saas.broadcom.com/manage/view/v1'
$BroadcomFields = 'product', 'releases', 'source', 'destination', 'ports', 'protocols', 'application', 'purpose'
$FieldOrder = @('id') + $BroadcomFields + 'scope', 'condition', 'sourceAddressKeys', 'destinationAddressKeys', 'note'
$Utf8 = New-Object System.Text.UTF8Encoding($false)

#region ---------- JSON ----------
function Read-JsonFile([string]$Path) { return [IO.File]::ReadAllText((Resolve-Path -LiteralPath $Path).ProviderPath) | ConvertFrom-Json }

function ConvertTo-JsonString([string]$Text) {
    if ($Text -notmatch '[^ -~]|["\\]') { return '"' + $Text + '"' }
    $json = New-Object System.Text.StringBuilder
    foreach ($c in $Text.ToCharArray()) {
        $n = [int]$c
        if ($c -ceq '"' -or $c -ceq '\') { [void]$json.Append('\').Append($c) }
        elseif ($n -lt 32 -or $n -gt 126) { [void]$json.Append('\u').Append($n.ToString('x4')) }
        else { [void]$json.Append($c) }
    }
    return '"' + $json.ToString() + '"'
}
function ConvertTo-JsonText($Value, [int]$Indent = -1) {
    # On one line, or indented when $Indent is 0 or more. ConvertTo-Json differs between PowerShell 5.1 and 7,
    # which would make every update a change of the whole file in Git.
    if ($null -eq $Value) { return 'null' }
    if ($Value -is [bool]) { return $Value.ToString().ToLowerInvariant() }
    if ($Value -is [string]) { return ConvertTo-JsonString $Value }
    if ($Value -is [ValueType]) { return ([IFormattable]$Value).ToString($null, [cultureinfo]::InvariantCulture) }
    if ($Value -is [System.Collections.IList]) { return '[' + (@(foreach ($v in $Value) { ConvertTo-JsonText $v }) -join ', ') + ']' }
    $next = if ($Indent -ge 0) { $Indent + 1 } else { -1 }
    $items = @(foreach ($p in $Value.PSObject.Properties) { "$(ConvertTo-JsonString $p.Name): $(ConvertTo-JsonText $p.Value $next)" })
    if ($Indent -lt 0 -or -not $items.Count) { return '{' + ($items -join ', ') + '}' }
    $pad = '  ' * $next
    return "{`n$pad" + ($items -join ",`n$pad") + "`n" + ('  ' * $Indent) + '}'
}
function ConvertTo-RulesJson($Rules) {
    # Endpoints and rules on one line each, so that Git shows a change per rule.
    $parts = foreach ($p in $Rules.PSObject.Properties) {
        $value = switch ($p.Name) {
            'endpoints' { "{`n" + (@($p.Value.PSObject.Properties | ForEach-Object { "    $(ConvertTo-JsonString $_.Name): $(ConvertTo-JsonText $_.Value)" }) -join ",`n") + "`n  }" }
            { $_ -in 'rules', 'additionalRules' } { "[`n" + (@($p.Value | ForEach-Object { "    $(ConvertTo-JsonText $_)" }) -join ",`n") + "`n  ]" }
            default { ConvertTo-JsonText $p.Value 1 }
        }
        "  $(ConvertTo-JsonString $p.Name): $value"
    }
    return "{`n" + ($parts -join ",`n") + "`n}`n"
}
function Write-TextFile([string]$Path, [string]$Text) {
    # Through a temporary file, so that an interrupted write does not leave half a file.
    [IO.File]::WriteAllText("$Path.tmp", $Text, $Utf8)
    Move-Item -LiteralPath "$Path.tmp" -Destination $Path -Force -Confirm:$false -WhatIf:$false
}
#endregion

#region ---------- Get the list from Broadcom ----------
function Invoke-Broadcom([string]$Path, $Body) {
    # Decodes the bytes itself: PowerShell 5.1 does not read a response without a character set as UTF-8.
    $request = @{ Uri = "$ApiUrl/$Path"; UseBasicParsing = $true; TimeoutSec = 120 }
    if ($Body) { $request.Method = 'Post'; $request.ContentType = 'application/json'; $request.Body = ConvertTo-Json $Body -Depth 5 -Compress }
    try { $response = Invoke-WebRequest @request }
    catch { throw "Cannot get the port list from Broadcom ($ApiUrl/$Path): $($_.Exception.Message) On a computer without internet access, use -InputPath with a list that was saved elsewhere with -SavePath." }
    try { return [Text.Encoding]::UTF8.GetString($response.RawContentStream.ToArray()) | ConvertFrom-Json }
    catch { throw "The answer of Broadcom ($ApiUrl/$Path) is not JSON. The website may have changed." }
}

function Get-BroadcomList([string]$VcfVersion) {
    [Net.ServicePointManager]::SecurityProtocol = [Net.ServicePointManager]::SecurityProtocol -bor [Net.SecurityProtocolType]::Tls12
    $ProgressPreference = 'SilentlyContinue'   # the progress bar makes a download in PowerShell 5.1 very slow
    $versions = Invoke-Broadcom 'vcfversions'
    $version = @($versions | Where-Object { $_.vcfVersion -eq $VcfVersion })
    if ($version.Count -ne 1) { throw "Broadcom has no port list for VCF $VcfVersion. Available: $(@($versions | ForEach-Object { $_.vcfVersion }) -join ', ')" }
    $mappings = Invoke-Broadcom "vcfproductreleasemappings/vcfversion/$($version[0].id)"
    $selection = @{}
    foreach ($m in $mappings) { if ($m.product.id) { $selection[$m.product.id] = @($m.release | ForEach-Object { $_.id } | Select-Object -Unique) } }
    if (-not $selection.Count) { throw "Broadcom gives no products for VCF $VcfVersion. The website may have changed." }
    $listings = Invoke-Broadcom 'vmwareproducts/fetch/listings' @{ payload = $selection }
    # Only the fields this script needs. The full list also has Broadcom's descriptions and names of employees.
    $rules = @(foreach ($l in $listings) {
            [pscustomobject]@{
                id = $l.id; port = $l.port; protocol = $l.protocol; source = $l.source; destination = $l.destination; purpose = $l.purpose; status = $l.status; active = "$($l.active)"
                product = $l.product.displayName; releases = @($l.releases | ForEach-Object { $_.displayName })
            }
        })
    return [pscustomobject]@{ vcfVersion = $VcfVersion; retrieved = Get-Date -Format 'yyyy-MM-dd'; listings = $rules }
}
#endregion

#region ---------- Convert a Broadcom rule ----------
function ConvertTo-CleanText([string]$Text) { return ($Text -replace '\s+', ' ').Trim() }

function ConvertFrom-PortText([string]$Text) {
    # '443, 1234', '389 / 636', '44500 to 44502', '3260 (iSCSI) 2049 (NFS)', 'Type 8, Code 0', 'Any'.
    # Nothing when there is no port number in it, such as 'user-configurable'.
    $t = ConvertTo-CleanText $Text
    if ($t -eq 'any') { return 'any' }
    if ($t -match '^type\s*(\d+)\W+code\s*(\d+)$') { return "type $($Matches[1]) code $($Matches[2])" }
    $t = $t -replace '\([^)]*\)', ' ' -replace '(\d)\s*(?:-|\u2013|\bto\b)\s*(\d)', '$1-$2' -replace '^49152/65535$', '49152-65535'
    $ports = @($t -split '[\s,;/]+|\band\b' | Where-Object { $_ })
    if (@($ports | Where-Object { $_ -notmatch '^\d{1,5}(-\d{1,5})?$' }).Count) { return }
    return $ports
}

function ConvertFrom-ProtocolText([string]$Text) {
    # An application protocol such as HTTPS is kept, with TCP as the protocol.
    $t = ConvertTo-CleanText $Text
    $result = [pscustomobject]@{ Protocols = @(); Application = $null; Known = $true }
    if ($t -match '^(ICMP|ESP)\b') { $result.Protocols = @($Matches[1].ToUpperInvariant()); return $result }
    $result.Protocols = @('TCP', 'UDP' | Where-Object { $t -match "\b$_\b" })
    if ($t -replace '\b(TCP|UDP|and)\b|[\s,/&]', '') {
        $result.Application = $t
        $result.Known = $result.Protocols.Count -or $t -match '^(HTTPS?|TLS|SSL|SOAP|NFS|gRPC|SSH|LDAPS?)\b'
    }
    if (-not $result.Protocols.Count) { $result.Protocols = @('TCP') }
    return $result
}

function ConvertFrom-Listing($Listing, $EndpointNames) {
    # The fields of a rule that come from Broadcom, in the notation of the port list.
    $protocol = ConvertFrom-ProtocolText $Listing.protocol
    $ports = @(ConvertFrom-PortText $Listing.port)
    $remarks = @()
    if (-not $ports.Count -and $protocol.Protocols[0] -cne 'ESP') { $remarks += "Broadcom gives no port number: '$(ConvertTo-CleanText $Listing.port)'." }
    if (-not $protocol.Known) { $remarks += "Broadcom gives the protocol as '$($protocol.Application)'; TCP is assumed." }
    $names = foreach ($side in 'source', 'destination') {
        # PowerShell cannot read names that differ only by upper and lower case, so the first notation counts.
        $name = ConvertTo-CleanText $Listing.$side
        if (-not $EndpointNames.ContainsKey($name)) { $EndpointNames[$name] = $name }
        $EndpointNames[$name]
    }
    $purpose = ConvertTo-CleanText $Listing.purpose
    if ($purpose -in '', '-') { $purpose = $null }
    $rule = [ordered]@{
        id = [string]$Listing.id; product = ConvertTo-CleanText $Listing.product; releases = @($Listing.releases); source = $names[0]; destination = $names[1]
        ports = $ports; protocols = $protocol.Protocols
    }
    if ($protocol.Application) { $rule.application = $protocol.Application }
    $rule.purpose = $purpose
    return [pscustomobject]@{ Rule = [pscustomobject]$rule; Remarks = $remarks -join ' ' }
}
#endregion

#region ---------- Compare ----------
function Get-FlowKey($Rule) { return ConvertTo-JsonText @($Rule.product, $Rule.source, $Rule.destination, @($Rule.ports), @($Rule.protocols)) }
function Get-PairKey($Rule) { return ConvertTo-JsonText @($Rule.product, $Rule.source, $Rule.destination) }

function Get-Differences($Old, $New) {
    foreach ($field in $BroadcomFields) {
        $a = ConvertTo-JsonText $Old.$field; $b = ConvertTo-JsonText $New.$field
        if ($a -cne $b) { [pscustomobject]@{ Field = $field; Old = $a; New = $b } }
    }
}
function Format-Rule($Rule) {
    $ports = if (@($Rule.ports).Count) { @($Rule.ports) -join ', ' } else { '(no port)' }
    return "[$($Rule.product)] $($Rule.source) -> $($Rule.destination)  $(@($Rule.protocols) -join '/') $ports"
}
function New-MergedRule($New, $Extra) {
    # Broadcom's fields of one rule with the fields of this project from another.
    $merged = [ordered]@{}
    foreach ($field in $FieldOrder) {
        $from = if ($field -in $BroadcomFields -or $field -eq 'id') { $New } else { $Extra }
        if ($from.PSObject.Properties[$field]) { $merged[$field] = $from.$field }
    }
    return [pscustomobject]$merged
}
function Join-Note([string]$Note, [string]$Text) { return (@($Note, $Text) | Where-Object { $_ }) -join ' ' }
#endregion

#region ---------- Main ----------
if (-not $RulesPath) { $RulesPath = Join-Path (Join-Path $PSScriptRoot 'firewall') 'vcf-9.1-firewall-rules.json' }
$RulesPath = (Resolve-Path -LiteralPath $RulesPath).ProviderPath
$current = Read-JsonFile $RulesPath

if ($SavePath) {
    $list = Get-BroadcomList $current.vcfVersion
    $target = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($SavePath)
    # Saving changes nothing in the port list, so it needs no confirmation; -WhatIf still works.
    if ($WhatIfPreference) { Write-Host "  WhatIf: $($list.listings.Count) rules would be saved to $target"; return }
    Write-TextFile $target (ConvertTo-Json $list -Depth 5)
    Write-Host "  $($list.listings.Count) rules saved to $target"
    return
}

if ($InputPath) {
    $list = Read-JsonFile $InputPath
    if (-not $list.listings -or -not $list.retrieved) { throw "'$InputPath' is not a list that was saved with -SavePath." }
    if ($list.vcfVersion -ne $current.vcfVersion) { throw "'$InputPath' is for VCF $($list.vcfVersion), but the port list is for VCF $($current.vcfVersion)." }
}
else { Write-Host "  Getting the port list for VCF $($current.vcfVersion) from Broadcom..."; $list = Get-BroadcomList $current.vcfVersion }

$warnings = New-Object System.Collections.Generic.List[string]
$today = Get-Date -Format 'yyyy-MM-dd'
$oldRules = @($current.rules)

# The product key of a product is the first one in the conditions of its rules
$productKey = @{}; $oldById = @{}
foreach ($r in $oldRules) { $oldById[$r.id] = $r; if (-not $productKey.ContainsKey($r.product)) { $productKey[$r.product] = @($r.condition.allProducts)[0] } }
$endpointNames = @{}
foreach ($p in $current.endpoints.PSObject.Properties) { $endpointNames[$p.Name] = $p.Name }

$incoming = New-Object System.Collections.Generic.List[object]; $seen = @{}; $unknown = @{}
foreach ($l in $list.listings) {
    if ($l.status -ne 'PUBLISHED' -or $l.active -ne 'true') { continue }
    if (-not $l.id -or -not $l.source -or -not $l.destination -or -not $l.product) { throw 'The list has rules without an id, product, source or destination. The website may have changed. The port list is not changed.' }
    if (-not $productKey.ContainsKey((ConvertTo-CleanText $l.product))) { $unknown[$l.product] = 1 + $unknown[$l.product]; continue }
    if ($seen.ContainsKey($l.id)) { continue }
    $seen[$l.id] = $true
    $incoming.Add((ConvertFrom-Listing $l $endpointNames))
}
foreach ($name in ($unknown.Keys | Sort-Object)) { $warnings.Add("Broadcom has a new product, '$name', with $($unknown[$name]) rules. They are left out, because the workbook key of this product is not known.") }

# A list that lacks a lot is more likely incomplete than correct
$lost = @($productKey.Keys | Where-Object { $name = $_; -not @($incoming | Where-Object { $_.Rule.product -eq $name }).Count } | Sort-Object)
$gone = @($oldRules | Where-Object { -not $seen.ContainsKey($_.id) })
if (-not $Force) {
    if ($lost.Count) { throw "The new list has no rules for: $($lost -join ', '). The port list is not changed. Check $($current.source.url) and use -Force if this is right." }
    if ($gone.Count -gt $oldRules.Count / 4) { throw "$($gone.Count) of the $($oldRules.Count) rules are not in the new list. The port list is not changed. Check $($current.source.url) and use -Force if this is right." }
}

# Broadcom sometimes publishes the same rule again with another id. Keep what this project added to it.
$goneByFlow = @{}
foreach ($r in $gone) { $key = Get-FlowKey $r; if (-not $goneByFlow.ContainsKey($key)) { $goneByFlow[$key] = New-Object System.Collections.Generic.Queue[object] }; $goneByFlow[$key].Enqueue($r) }
$byPair = @{}
foreach ($r in $oldRules) { $key = Get-PairKey $r; if (-not $byPair.ContainsKey($key)) { $byPair[$key] = @() }; $byPair[$key] += $r }

$added = New-Object System.Collections.Generic.List[object]; $changed = New-Object System.Collections.Generic.List[object]; $review = New-Object System.Collections.Generic.List[object]
$replacement = @{}   # old id -> new rule, to keep the order of the file
foreach ($item in $incoming) {
    $new = $item.Rule; $old = $oldById[$new.id]
    if (-not $old) { $key = Get-FlowKey $new; if ($goneByFlow.ContainsKey($key) -and $goneByFlow[$key].Count) { $old = $goneByFlow[$key].Dequeue() } }
    if ($old) {
        $merged = New-MergedRule $new $old
        $differences = @(Get-Differences $old $new)
        if ($old.id -cne $new.id) { $differences = @([pscustomobject]@{ Field = 'id'; Old = ConvertTo-JsonText $old.id; New = ConvertTo-JsonText $new.id }) + $differences }
        $moved = @($differences | Where-Object { $_.Field -in 'source', 'destination', 'product' })
        # A note is usually about the port or the endpoint, so it may no longer be right either
        $noted = @($differences | Where-Object { $old.note -and $_.Field -in 'ports', 'protocols' })
        $reasons = @()
        if ($moved.Count -or $noted.Count) { $reasons = @("Review: changed by Broadcom ($today): $(@(@($moved) + @($noted) | ForEach-Object { "$($_.Field) was $($_.Old -replace '"', "'")" }) -join '; ').") }
        if ($differences.Count -and $item.Remarks -and "$($old.note)" -notlike "*$($item.Remarks)*" -and @($differences | Where-Object { $_.Field -in 'ports', 'protocols', 'application' }).Count) { $reasons += $item.Remarks }
        foreach ($side in 'source', 'destination') { if (@($moved | Where-Object { $_.Field -eq $side }).Count) { $merged.PSObject.Properties.Remove("${side}AddressKeys") } }
        if ($reasons.Count) {
            $merged | Add-Member -NotePropertyName note -NotePropertyValue (Join-Note $old.note ($reasons -join ' ')) -Force
            $review.Add($merged)
        }
        if ($differences.Count) { $changed.Add([pscustomobject]@{ Id = $new.id; Rule = $merged; Differences = $differences }) }
        $replacement[$old.id] = $merged
        continue
    }
    # A new rule: the condition most rules between these endpoints have, or else only the product
    $similar = @($byPair[(Get-PairKey $new)] | Where-Object { $_ } | Group-Object { ConvertTo-JsonText @($_.scope, $_.condition) } | Sort-Object Count -Descending)
    if ($similar.Count) {
        $extra = [ordered]@{ scope = $similar[0].Group[0].scope; condition = $similar[0].Group[0].condition }
        $basis = 'the condition is copied from the other rules between these endpoints'
    }
    else {
        $types = @($new.source, $new.destination | ForEach-Object { $e = $current.endpoints.$_; if ($e) { $e.type } })
        $scope = if ($types -contains 'loopback') { 'loopback' } elseif ($types.Count -eq 2 -and $types[0] -eq 'cluster' -and $types[1] -eq 'cluster') { 'cluster' } else { 'network' }
        $extra = [ordered]@{ scope = $scope; condition = [pscustomobject]@{ allProducts = @($productKey[$new.product]) } }
        $basis = 'the condition is only the product'
    }
    $extra.note = Join-Note "Review: new in the Broadcom list ($today); $basis." $item.Remarks
    $merged = New-MergedRule $new ([pscustomobject]$extra)
    $added.Add($merged); $review.Add($merged)
}
$removed = @($oldRules | Where-Object { -not $replacement.ContainsKey($_.id) })

# Keep the order of the file; a new rule comes after the last rule between the same endpoints or of the same product
$rules = New-Object System.Collections.Generic.List[object]
foreach ($r in $oldRules) { if ($replacement.ContainsKey($r.id)) { $rules.Add($replacement[$r.id]) } }
foreach ($r in $added) {
    $pair = -1; $product = -1
    for ($i = 0; $i -lt $rules.Count; $i++) {
        if ($rules[$i].product -cne $r.product) { continue }
        $product = $i
        if ($rules[$i].source -ceq $r.source -and $rules[$i].destination -ceq $r.destination) { $pair = $i }
    }
    $at = if ($pair -ge 0) { $pair + 1 } elseif ($product -ge 0) { $product + 1 } else { $rules.Count }
    $rules.Insert($at, $r)
}

# New endpoints. Endpoints without rules stay: the link to the workbook is work of this project.
$newEndpoints = @($rules | ForEach-Object { $_.source; $_.destination } | Select-Object -Unique | Where-Object { -not $current.endpoints.PSObject.Properties[$_] } | Sort-Object)
if ($newEndpoints.Count) {
    $all = @{}
    foreach ($p in $current.endpoints.PSObject.Properties) { $all[$p.Name] = $p.Value }
    foreach ($name in $newEndpoints) { $all[$name] = [pscustomobject][ordered]@{ type = 'manual'; note = "Review: new in the Broadcom list ($today); not linked to the workbook yet."; verify = $true } }
    $names = [string[]]@($all.Keys); [Array]::Sort($names, [StringComparer]::Ordinal)
    $sorted = [ordered]@{}; foreach ($name in $names) { $sorted[$name] = $all[$name] }
    $current.endpoints = [pscustomobject]$sorted
}

# The counts per product key; the overview skips products without conditions
$own = @{}; $used = @{}
foreach ($r in $rules) {
    $first = @($r.condition.allProducts)[0]; $own[$first] = 1 + $own[$first]
    foreach ($key in (@($r.condition.allProducts) + @($r.condition.anyProducts) | Where-Object { $_ } | Select-Object -Unique)) { $used[$key] = 1 + $used[$key] }
}
foreach ($p in $current.workbook.productKeys.PSObject.Properties) { $p.Value.ownRules = [int]$own[$p.Name]; $p.Value.usedInConditions = [int]$used[$p.Name] }
$current.rules = $rules.ToArray()
$current.source.retrieved = $list.retrieved
$current.source.ruleCount = $rules.Count

# Corrections of rules that this update touches
if (-not $CustomRulesPath) { $CustomRulesPath = Join-Path (Split-Path $RulesPath) 'custom-firewall-rules.json' }
if (Test-Path -LiteralPath $CustomRulesPath) {
    $changedIds = @{}; foreach ($c in $changed) { foreach ($d in $c.Differences) { $changedIds[$(if ($d.Field -eq 'id') { $d.Old.Trim('"') } else { $c.Id })] = "is changed ($(@($c.Differences | ForEach-Object { $_.Field }) -join ', '); id is now $($c.Id))" } }
    foreach ($r in $removed) { $changedIds[$r.id] = 'is removed' }
    foreach ($c in (Read-JsonFile $CustomRulesPath).corrections) { if ($c -and $changedIds.ContainsKey("$($c.id)")) { $warnings.Add("You have a correction for rule $($c.id), which $($changedIds["$($c.id)"]). Check the correction.") } }
}

# Show the differences
Write-Host "  Port list of $($list.retrieved): $($added.Count) added, $($changed.Count) changed, $($removed.Count) removed, $($rules.Count) rules in total."
if ($added.Count) { Write-Host "`n  Added" -ForegroundColor Green; foreach ($r in $added) { Write-Host "    + $(Format-Rule $r)  $($r.purpose)" -ForegroundColor Green } }
if ($changed.Count) {
    Write-Host "`n  Changed" -ForegroundColor Yellow
    foreach ($c in $changed) { Write-Host "    ~ $(Format-Rule $c.Rule)" -ForegroundColor Yellow; foreach ($d in $c.Differences) { Write-Host "        $($d.Field): $($d.Old) -> $($d.New)" } }
}
if ($removed.Count) { Write-Host "`n  Removed" -ForegroundColor Red; foreach ($r in $removed) { Write-Host "    - $(Format-Rule $r)  $($r.purpose)" -ForegroundColor Red } }
if ($added.Count + $changed.Count + $removed.Count) { Write-Host '' }
if ($newEndpoints.Count) { $warnings.Add("$($newEndpoints.Count) new endpoint(s) are not linked to the workbook: $($newEndpoints -join '; ')") }
if ($review.Count) { $warnings.Add("$($review.Count) rule(s) need a review. They get a note that starts with 'Review:' and the status Check in the firewall overview.") }
foreach ($w in $warnings) { Write-Host "  [WARN] $w" -ForegroundColor Yellow }

# Write
$text = ConvertTo-RulesJson $current
$written = $false
if ($text -ceq ([IO.File]::ReadAllText($RulesPath) -replace "`r`n", "`n")) { Write-Host '  The port list is up to date.' }
elseif ($PSCmdlet.ShouldProcess($RulesPath, "Write the port list ($($added.Count) added, $($changed.Count) changed, $($removed.Count) removed)")) {
    $backup = [IO.Path]::ChangeExtension($RulesPath, '.previous.json')
    Copy-Item -LiteralPath $RulesPath -Destination $backup -Force -Confirm:$false
    Write-TextFile $RulesPath $text
    $written = $true
    Write-Host "  Written: $RulesPath"
    Write-Host "  The previous version is in $backup"
}
else { Write-Host '  Nothing is written.' }
[pscustomobject]@{ Added = $added.ToArray(); Changed = $changed.ToArray(); Removed = $removed; Review = $review.ToArray(); NewEndpoints = $newEndpoints; Warnings = $warnings.ToArray(); Written = $written }
#endregion
