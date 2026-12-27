<#
.SYNOPSIS
    Builds an Excel overview of the firewall rules for VCF 9.1 from a Planning and Preparation Workbook.

.DESCRIPTION
    Reads a filled-in VCF 9.1.1 / 9.1.2 Planning and Preparation Workbook (.xlsx) and combines the choices and
    addresses in it with the port list in firewall\vcf-9.1-firewall-rules.json. The result is an .xlsx file:

      Summary     Choices read from the workbook, warnings and what the overview does not cover
      Rules       One row per source, destination and domain, with addresses, protocol and ports
      Conditions  The questions the workbook does not answer, with the number of rules behind each
      Endpoints   Every source and destination in the rules, with the address and where it is filled in

    Status on the Rules sheet:

      Required    Applies according to the workbook
      Decide      Applies only if the text in the Condition column is true; the workbook cannot tell
      Check       Applies, but the port or the endpoint is uncertain; see Remarks

    Nothing is silently guessed: an address that is not in the workbook is written as MISSING (it belongs in the
    workbook) or TO FILL IN (it is not a workbook value). Rules inside one appliance or cluster are left out.

    The workbook is read from the saved cell values, so save it in Excel first. The script makes no network
    connections. Excel and extra modules are not needed. Works in Windows PowerShell 5.1 and PowerShell 7.

.PARAMETER WorkbookPath
    The filled-in Planning and Preparation Workbook.

.PARAMETER OutputFolder
    Folder for the overview. Default: .\vcf-specs. Every run writes a new file, <domain>-firewall-<date>.xlsx.

.PARAMETER RulesPath
    The port list. Default: firewall\vcf-9.1-firewall-rules.json next to this script.
    Update-VcfFirewallRules.ps1 updates it.

.PARAMETER CustomRulesPath
    Your own rules, corrections and addresses. Default: custom-firewall-rules.json in the folder of the port list,
    if it exists. See firewall\README.md for the format. Use '' to ignore the default file.

.PARAMETER IncludeProduct
    Products to include, whatever the workbook says. Use this for products the workbook only has on a hidden
    sheet, such as products_dsm, products_vdefend, products_live_recovery and products_private_ai.

.PARAMETER ExcludeProduct
    Products to leave out, whatever the workbook says.

.EXAMPLE
    .\New-VcfFirewallOverview.ps1 -WorkbookPath .\pnp.xlsx

.EXAMPLE
    .\New-VcfFirewallOverview.ps1 -WorkbookPath .\pnp.xlsx -IncludeProduct products_dsm, products_vdefend

.NOTES
    Version 1.2 - VCF 9.1.1 / 9.1.2 Planning and Preparation Workbook.

    1.2  No fixed cells any more: values are found by their cell name, or by their key or note in the workbook.
    1.1  Own rules, corrections and addresses from custom-firewall-rules.json (-CustomRulesPath).
    1.0  First version.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory)][string]$WorkbookPath,
    [string]$OutputFolder = (Join-Path (Get-Location) 'vcf-specs'),
    [string]$RulesPath,
    [string]$CustomRulesPath,
    [string[]]$IncludeProduct = @(),
    [string[]]$ExcludeProduct = @()
)

$ErrorActionPreference = 'Stop'
$ScriptVersion = '1.2'
$AclSheet = 'VCF ACL Summary'
$MainNs = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
$RelNs = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem

#region ---------- Own rules and corrections ----------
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
#endregion

#region ---------- Read the workbook ----------
function Read-ZipXml([string]$EntryName) {
    $entry = $Script:Zip.GetEntry($EntryName)
    if (-not $entry) { return $null }
    $reader = New-Object System.IO.StreamReader($entry.Open())
    try { $xml = New-Object System.Xml.XmlDocument; $xml.PreserveWhitespace = $true; $xml.LoadXml($reader.ReadToEnd()); return , $xml } finally { $reader.Dispose() }
}
function Select-Xml2($Node, [string]$XPath) {
    $doc = if ($Node -is [System.Xml.XmlDocument]) { $Node } else { $Node.OwnerDocument }
    $ns = New-Object System.Xml.XmlNamespaceManager($doc.NameTable); $ns.AddNamespace('x', $MainNs)
    return , $Node.SelectNodes($XPath, $ns)
}

function Open-Workbook([string]$Path) {
    # Reads the sheet list, the shared strings and the defined names. Sheets are read when they are first needed.
    $Script:Zip = [System.IO.Compression.ZipFile]::OpenRead((Resolve-Path -LiteralPath $Path).ProviderPath)
    $book = Read-ZipXml 'xl/workbook.xml'
    if (-not $book) { throw "'$Path' is not an .xlsx workbook." }
    $targets = @{}
    foreach ($rel in (Read-ZipXml 'xl/_rels/workbook.xml.rels').DocumentElement.ChildNodes) { if ($rel.Attributes) { $targets[$rel.GetAttribute('Id')] = $rel.GetAttribute('Target') } }
    $Script:SheetFiles = @{}; $Script:Sheets = @{}
    foreach ($s in (Select-Xml2 $book '//x:sheets/x:sheet')) {
        $target = $targets[$s.GetAttribute('id', $RelNs)].TrimStart('/')
        if (-not $target.StartsWith('xl/')) { $target = "xl/$target" }
        $Script:SheetFiles[$s.GetAttribute('name')] = $target
    }
    $Script:Names = @{}
    foreach ($d in (Select-Xml2 $book '//x:definedNames/x:definedName')) {
        if ($d.InnerText -match "^'?(.+?)'?!\`$?([A-Z]+)\`$?(\d+)$" -and -not $d.HasAttribute('localSheetId')) {
            $Script:Names[$d.GetAttribute('name')] = [pscustomobject]@{ Sheet = $Matches[1] -replace "''", "'"; Cell = $Matches[2] + $Matches[3] }
        }
    }
    $Script:Shared = New-Object System.Collections.Generic.List[string]
    $strings = Read-ZipXml 'xl/sharedStrings.xml'
    if ($strings) { foreach ($si in (Select-Xml2 $strings '//x:si')) { $Script:Shared.Add((@(Select-Xml2 $si './x:t | ./x:r/x:t') | ForEach-Object { $_.InnerText }) -join '') } }
}

function Get-Cell([string]$Sheet, [string]$Ref) {
    # The saved value of a cell. Empty cells, errors and the workbook's own markers for "no value" give $null.
    if (-not $Script:Sheets.ContainsKey($Sheet)) {
        $cells = @{}
        if ($Script:SheetFiles.ContainsKey($Sheet)) {
            foreach ($c in (Select-Xml2 (Read-ZipXml $Script:SheetFiles[$Sheet]) '//x:sheetData/x:row/x:c')) {
                $type = $c.GetAttribute('t')
                if ($type -eq 'e') { continue }
                $text = $null
                foreach ($child in $c.ChildNodes) { if ($child.LocalName -in 'v', 'is') { $text = $child.InnerText } }
                if ($type -eq 's' -and $null -ne $text) { $text = $Script:Shared[[int]$text] }
                if ($text) { $cells[$c.GetAttribute('r')] = $text.Trim() }
            }
        }
        $Script:Sheets[$Sheet] = $cells
    }
    $value = $Script:Sheets[$Sheet][$Ref]
    if (-not $value -or $value -match '^(Value Missing|N/A|0)$') { return $null }
    return $value
}
function Get-Name([string]$Name) { $n = $Script:Names[$Name]; if ($n) { return Get-Cell $n.Sheet $n.Cell }; return $null }
function Get-NameCell([string]$Name) { $n = $Script:Names[$Name]; if ($n) { return "'$($n.Sheet)'!$($n.Cell)" }; return $null }
function Get-NextColumn([string]$Column, [int]$Offset) {
    $n = 0; foreach ($ch in $Column.ToCharArray()) { $n = $n * 26 + [int]$ch - 64 }
    return ConvertTo-ColumnName ($n + $Offset)
}
function Read-AclSheet {
    # The row of every key, and the columns, which have the headers "Key (...)", "Value", "Type" and "Source / Notes".
    [void](Get-Cell $AclSheet 'A1')
    $cells = $Script:Sheets[$AclSheet]
    $header = $cells.Keys | Where-Object { $cells[$_] -like 'Key *(*' } | Sort-Object { [int]($_ -replace '\D', '') } | Select-Object -First 1
    if (-not $header) { throw "The sheet '$AclSheet' has no header 'Key'. Is this a VCF 9.1.1 or 9.1.2 Planning and Preparation Workbook?" }
    $headerRow = $header -replace '\D', ''; $keyColumn = $header -replace '\d', ''
    $Script:AclValue = $Script:AclSource = $null
    foreach ($ref in $cells.Keys) {
        if ($ref -match "^([A-Z]+)$headerRow$") { if ($cells[$ref] -eq 'Value') { $Script:AclValue = $Matches[1] } elseif ($cells[$ref] -like 'Source*') { $Script:AclSource = $Matches[1] } }
    }
    if (-not $Script:AclValue -or -not $Script:AclSource) { throw "The sheet '$AclSheet' has no header 'Value' or 'Source / Notes'." }
    $Script:AclRows = @{}
    foreach ($ref in $cells.Keys) { if ($ref -match "^$keyColumn(\d+)$") { $Script:AclRows[$cells[$ref]] = [int]$Matches[1] } }
}
function Get-AclCell([string]$Key) { return "'$AclSheet'!$Script:AclValue$($Script:AclRows[$Key])" }
function Get-Acl([string]$Key) { if ($Script:AclRows.ContainsKey($Key)) { return Get-Cell $AclSheet "$Script:AclValue$($Script:AclRows[$Key])" }; return $null }
function Find-NotedCell([string]$Sheet, [string]$Note) {
    # A cell without a name: the value stands left of its text in the column Notes.
    [void](Get-Cell $Sheet 'A1')
    $cells = $Script:Sheets[$Sheet]
    foreach ($ref in $cells.Keys) {
        if (($cells[$ref] -replace '\s+', ' ') -eq $Note -and $ref -notmatch '^A\d') { return [pscustomobject]@{ Sheet = $Sheet; Cell = "$(Get-NextColumn ($ref -replace '\d', '') -1)$($ref -replace '\D', '')" } }
    }
    return $null
}
#endregion

#region ---------- Products and conditions ----------
function Get-ProductChoices($ProductKeys) {
    # The ACL sheet decides, except where its formula does not match the choices elsewhere in the workbook.
    $choices = @{}
    foreach ($key in $ProductKeys) {
        $acl = Get-Acl $key
        $mgmt = $wld = $acl -eq 'Included'
        $basis = Get-AclCell $key
        # Per domain: the named range that holds the choice. A name that does not exist leaves the ACL value.
        $perDomain = switch ($key) {
            'products_avi_load_balancer' { 'mgmt_avi_loadbalancer_result', 'wld_avi_loadbalancer_result' }
            'products_vks' { 'mgmt_supervisor_result', 'wld_iaas_result' }
            'products_hcx' { 'mgmt_hcx_result', 'wld_hcx_result' }
        }
        if ($perDomain) {
            $values = @($perDomain | ForEach-Object { Get-Name $_ })
            if ($values[0]) { $mgmt = $values[0] -eq 'Included' }
            if ($values[1]) { $wld = $values[1] -eq 'Included' }
            if ($values[0] -or $values[1]) { $basis = (@($perDomain | ForEach-Object { Get-NameCell $_ }) | Where-Object { $_ }) -join ' and ' }
            if ($key -eq 'products_hcx' -and $acl -eq 'Included') { $mgmt = $true; $basis += "; '$AclSheet' says Included" }
            if ($key -eq 'products_vks') { $basis += "; the ACL sheet says Included as soon as a drop-down has its default value" }
        }
        switch ($key) {
            'products_mgmt_nsx_edge' { $wld = $false }
            'products_wld_nsx_edge' { $mgmt = $false }
            'products_vsan' {
                $storage = Get-Name 'wld_principal_storage_chosen'
                if ($storage) { $wld = $storage -like 'vSAN*'; $basis += "; workload domain: $(Get-NameCell 'wld_principal_storage_chosen')" }
            }
            'products_vcf_vidb' {
                # The ACL sheet looks at the authentication setup, but the Identity Broker is already there after bring-up.
                $cell = 'flt_vidb_vip_ip', 'flt_vidb_vip_fqdn' | Where-Object { Get-Name $_ } | Select-Object -First 1
                if (-not $mgmt -and $cell) { $mgmt = $wld = $true; $basis = "$(Get-NameCell "input_$cell") is filled in; the ACL sheet looks only at the authentication setup" }
            }
            'products_vcf_automation' {
                # The ACL formula is the wrong way round: 'Unselected' means that Automation IS deployed at bring-up.
                $skipped = $Script:Deferred -and (Get-Name 'flt_def_vcf_skip_vcfa_chosen') -eq 'Selected'
                if ((Get-Name 'mgmt_domain_vcf_automation_later_chosen') -eq 'Unselected') {
                    $mgmt = $wld = -not $skipped
                    $basis = "$(Get-NameCell 'mgmt_domain_vcf_automation_later_chosen') is Unselected, so VCF Automation is deployed; the ACL sheet reads this the other way round"
                    if ($skipped) { $basis = "$(Get-NameCell 'flt_def_vcf_skip_vcfa_chosen') skips VCF Automation" }
                }
                elseif ($mgmt) { $basis += '; an existing instance, or deployed later' }
            }
        }
        if ($key -in $IncludeProduct) { $mgmt = $wld = $true; $basis = '-IncludeProduct' }
        if ($key -in $ExcludeProduct) { $mgmt = $wld = $false; $basis = '-ExcludeProduct' }
        $wld = $wld -and $Script:HasWorkload
        $choices[$key] = [pscustomobject]@{ Key = $key; Acl = $acl; Mgmt = $mgmt; Wld = $wld; Shared = $mgmt -or $wld; Basis = $basis }
    }
    return $choices
}

function Test-Product([string]$Key, [string]$Domain) { return [bool]$Script:Products[$Key].$Domain }

function Get-FlagState([string]$Flag, [string]$Domain) {
    # 'true', 'false' or, when the workbook does not settle it, the question to answer.
    if ($Flag -eq 'condition_active_directory') {
        if ((Get-Name 'flt_vidb_identity_provider_chosen') -ne 'AD/LDAP') { return 'false' }
        if ((Get-Name 'flt_vidb_result') -eq 'Included') { return 'true' }
        return 'Active Directory is the identity provider'
    }
    $domains = if ($Domain -eq 'Shared') { 'mgmt', 'wld' } else { $Domain.ToLowerInvariant() }
    foreach ($d in $domains) {
        if ($d -eq 'wld' -and -not $Script:HasWorkload) { continue }
        if ((Get-Acl ($Flag -replace '^condition_', "condition_${d}_")) -eq 'true') { return 'true' }
        # A stretched cluster always has a witness, also when its FQDN is not filled in yet.
        if ($Flag -eq 'condition_vsan_witness' -and $Script:Stretched[$d]) { return 'true' }
    }
    return 'false'
}

function Get-RuleCondition($Rule, [string]$Domain) {
    # $null when the rule does not apply; otherwise the open questions and whether it is for the deployment only.
    $c = $Rule.condition
    foreach ($key in $c.allProducts) { if (-not (Test-Product $key $Domain)) { return $null } }
    if ($c.anyProducts -and -not @($c.anyProducts | Where-Object { Test-Product $_ $Domain }).Count) { return $null }
    $open = @(); $deployment = $false
    foreach ($flag in $c.flags) {
        $state = Get-FlagState $flag $Domain
        if ($state -eq 'false') { return $null }
        if ($state -ne 'true') { $open += $state }
    }
    if ($c.when) {
        foreach ($part in ($c.when -split ';\s*')) {
            if ($part -eq 'During deployment with VCF Installer' -and $Script:UsesInstaller) { $deployment = $true } else { $open += $part }
        }
    }
    return [pscustomobject]@{ Open = $open -join ' AND '; Deployment = $deployment }
}
#endregion

#region ---------- Addresses ----------
function ConvertTo-IPNumber([string]$Ip) {
    $octets = $Ip.Split('.'); $number = [int64]0
    if ($Ip -notmatch '^\d{1,3}(\.\d{1,3}){3}$') { return $null }
    foreach ($o in $octets) { if ([int]$o -gt 255) { return $null }; $number = $number * 256 + [int]$o }
    return $number
}
function ConvertTo-Subnet([string]$Cidr) {
    # 192.0.2.129/26 -> 192.0.2.128/26. Text that is not an IPv4 CIDR gives $null.
    if ($Cidr -notmatch '^\s*([\d.]+)/(\d{1,2})\s*$' -or [int]$Matches[2] -gt 32) { return $null }
    $bits = [int]$Matches[2]; $ip = ConvertTo-IPNumber $Matches[1]
    if ($null -eq $ip) { return $null }
    $size = [int64][math]::Pow(2, 32 - $bits); $net = $ip - ($ip % $size)
    return '{0}.{1}.{2}.{3}/{4}' -f (($net -shr 24) -band 255), (($net -shr 16) -band 255), (($net -shr 8) -band 255), ($net -band 255), $bits
}
function Join-ConsecutiveIP([string[]]$Values) {
    # Three or more addresses in a row become one range.
    $run = @()
    foreach ($value in @($Values) + '') {
        $number = ConvertTo-IPNumber $value
        if ($run.Count -and $null -ne $number -and $number -eq (ConvertTo-IPNumber $run[-1]) + 1) { $run += $value; continue }
        if ($run.Count -ge 3) { "$($run[0])-$($run[-1])" } else { $run }
        $run = @(if ($value) { $value })
    }
}

function Get-KeyValue([string]$Key) {
    # Value of a key on the ACL sheet or of a named range, with an FQDN or the deferred cells as fallback.
    $isAcl = $Script:AclRows.ContainsKey($Key)
    if ($Key -match '^subnet_|_cidr$') {
        # The ACL sheet turns the gateway into x.x.x.0, which is wrong for a subnet other than /24. Use the input cell.
        foreach ($text in @(Get-InputNames $Key | ForEach-Object { Get-Name $_ }) + @(if ($isAcl) { Get-Acl $Key })) { $subnet = ConvertTo-Subnet $text; if ($subnet) { return $subnet } }
        return $null
    }
    $value = if ($isAcl) { Get-Acl $Key } else { Get-Name $Key }
    if (-not $value -and $Script:Deferred -and $Key -like 'ip_vcfa_*') {
        $value = Get-Name @{ ip_vcfa_vip = 'flt_def_vra_virtual_ip'; ip_vcfa_sr = 'flt_def_auto_sr_ip'; ip_vcfa_pool_start = 'flt_def_auto_node_pool_start_ip'; ip_vcfa_pool_end = 'flt_def_auto_node_pool_end_ip' }[$Key]
    }
    # The workbook takes the Edge address out of its CIDR with a function that older Excel versions do not have.
    if (-not $value -and $Key -match '^ip_(mgmt|wld)_nsx_(en\d)$') { $value = "$(Get-Name "input_$($Matches[1])_az1_$($Matches[2])_mgmt_cidr")".Split('/')[0] }
    # This address has a cell in the workbook, but no name and no place on the ACL sheet.
    if (-not $value -and $Key -eq 'ip_vcfa_sr' -and -not $Script:Deferred) { if ($Script:VcfaRuntimeCell) { $value = Get-Cell $Script:VcfaRuntimeCell.Sheet $Script:VcfaRuntimeCell.Cell } }
    if (-not $value) { $value = if ($isAcl) { Get-Acl ($Key -replace '^ip_', 'fqdn_') } elseif ($Key -match '_ip$') { Get-Name ($Key -replace '_ip$', '_fqdn') } }
    return $value
}

function Get-InputNames([string]$Key) {
    # Named ranges where someone may fill in a key, the input cells first. On the ACL sheet, the column Source / Notes has the name.
    $name = $Key
    if ($Script:AclRows.ContainsKey($Key)) {
        $source = Get-Cell $AclSheet "$Script:AclSource$($Script:AclRows[$Key])"
        if ($source -match 'Day-0:\s*(\w+).*Deferred:\s*(\w+).*Switch:\s*(\w+)') { $name = if ((Get-Name $Matches[3]) -eq 'Selected') { $Matches[2] } else { $Matches[1] } }
        else { $name = "$source" -replace '1\.\.16', '1' }
    }
    return "input_$name", "input_$($name -replace '_ip$', '_cidr')", "input_$($name -replace '_cidr$', '_gateway_cidr')", $name
}
function Get-KeyCell([string]$Key) {
    # The cell where someone fills in this value: the input cell when it can be traced, otherwise the calculated one.
    if ($Key -eq 'ip_vcfa_sr' -and -not $Script:Deferred -and $Script:VcfaRuntimeCell) { return "'$($Script:VcfaRuntimeCell.Sheet)'!$($Script:VcfaRuntimeCell.Cell)" }
    foreach ($n in (Get-InputNames $Key)) { $cell = Get-NameCell $n; if ($cell) { return $cell } }
    if ($Script:AclRows.ContainsKey($Key)) { return Get-AclCell $Key }
    return "named range $Key"
}

function Get-Az2Keys([string]$Key) {
    # Named ranges of the second availability zone that belong to a key on the ACL sheet, which has only the first.
    if ($Key -notmatch '^(ip|subnet)_(mgmt|wld)_(esxi_hosts|esxi_mgmt|vmotion|vsan|host_overlay)(_pool_start|_pool_end)?$') { return }
    $d = $Matches[2]; $what = $Matches[3]; $pool = $Matches[4]
    if (-not $Script:Stretched[$d]) { return }
    if ($what -eq 'esxi_hosts') { return , @(1..16 | ForEach-Object { "${d}_az2_host${_}_mgmt_ip" }) }
    $net = if ($what -eq 'esxi_mgmt') { 'mgmt' } elseif ($what -eq 'vsan' -and $d -eq 'wld') { 'principal_storage' } else { $what }
    if ($pool) { return "${d}_az2_${net}${pool}_ip" }
    return "${d}_az2_${net}_cidr"
}

function Get-Addresses([string[]]$Keys) {
    # Addresses behind a list of keys. A subnet is used only when the hosts or the pool before it are not filled in.
    $found = New-Object System.Collections.Generic.List[string]; $missing = New-Object System.Collections.Generic.List[string]
    $fqdnKeys = @($Keys | Where-Object { $_ -match '^fqdn_|_fqdn$' })
    $covered = $false; $pending = @()
    foreach ($key in $Keys) {
        if ($key -in $fqdnKeys -or $key -match '_pool_end(_ip)?$') { continue }   # the end of a pool is read with its start
        if ($key -match '^subnet_|_cidr$') {
            if ($covered) { $covered = $false; continue }
            $value = Get-KeyValue $key
            if ($value) { $found.Add($value) } elseif ($pending.Count) { $pending | ForEach-Object { $missing.Add($_) } } else { $missing.Add($key) }
            $pending = @(); continue
        }
        if ($pending.Count) { $pending | ForEach-Object { $missing.Add($_) }; $pending = @() }
        $covered = $false
        $value = if ($key -match '_host1_mgmt_ip$') { (@(1..16 | ForEach-Object { Get-KeyValue ($key -replace 'host1_', "host${_}_") }) | Where-Object { $_ }) -join ',' } else { Get-KeyValue $key }
        if ($key -match '_pool_start(_ip)?$') {
            $endKey = $key -replace '_pool_start', '_pool_end'; $end = Get-KeyValue $endKey
            if ($value -and $end) { $value = "$value-$end" } elseif ($value -or $end) { $missing.Add($(if ($value) { $endKey } else { $key })); $value = "$value$end" }
        }
        if ($value) { foreach ($v in ($value -split '\s*,\s*')) { if ($v -and -not $found.Contains($v)) { $found.Add($v) } }; $covered = $true }
        elseif ($key -match '_pool_start(_ip)?$|esxi_hosts$|_host1_mgmt_ip$') { $pending = @($key) }
        elseif (-not (Test-OptionalKey $key)) { $missing.Add($key) }
    }
    if ($pending.Count) { $pending | ForEach-Object { $missing.Add($_) } }
    if (-not $found.Count -and $fqdnKeys.Count) {
        foreach ($key in $fqdnKeys) { $value = Get-KeyValue $key; if ($value) { $found.Add($value) } }
        if ($found.Count) { $missing.Clear() } elseif (-not $missing.Count) { $missing.Add($fqdnKeys[0]) }
    }
    return [pscustomobject]@{ Found = $found; Missing = $missing }
}

function Test-OptionalKey([string]$Key) {
    # Cells that may stay empty: second servers, and the extra nodes of a deployment model with one node.
    if ($Key -match '^ip_(dns2|ntp2)$|avilb_mgr[abc]') { return $true }
    $model = if ($Key -like 'ip_wld_*') { Get-Name 'wld_nsx_ha_mode_chosen' } else { Get-Name 'mgmt_domain_vcf_operations_ha_mode_chosen' }
    return ($model -like 'Simple*') -and ($Key -match '_nsxt_mgr[bc]$|^ip_ops_(vip|nodeb|nodec)$')
}

function Resolve-Endpoint([string]$Name, [string]$Domain, $Override) {
    # Address of an endpoint in a domain: Mgmt, Wld or Shared.
    $id = "$Name|$Domain|$($Override | ConvertTo-Json -Compress)"
    if ($Script:Resolved.ContainsKey($id)) { return $Script:Resolved[$id] }
    $endpoint = $Script:Rules.endpoints.$Name
    if ($Override -and "$($Override.mgmt)" -match 'overlay') { $Name += ' (overlay network)' }
    if (-not $endpoint) { throw "Endpoint '$Name' is not in the port list." }
    $result = [pscustomobject]@{ Name = $Name; Id = $Name.ToLowerInvariant(); Type = $endpoint.type; Domain = 'Shared'; Address = "TO FILL IN: $Name"; Complete = $false; Where = ''; Note = $endpoint.note; Verify = [bool]$endpoint.verify }
    if ($endpoint.address -and -not $Override) { $result.Address = @($endpoint.address) -join "`n"; $result.Complete = $true }
    elseif ($Override -or $endpoint.type -eq 'workbook') {
        $sets = if ($Override) { $Override } else { $endpoint.addressKeys }
        $d = $Domain.ToLowerInvariant()
        $keys = @()
        if ($sets) { $keys = @(@($sets.shared) + @($sets.$d) | Where-Object { $_ } | Select-Object -Unique) }
        if (-not $Override) { $keys += @($endpoint.workbookNames | Where-Object { $_ -and ($_ -notmatch '^(?:input_)?(mgmt|wld)_' -or $Matches[1] -eq $d) }) }
        # Edge addresses count only in a domain that has NSX Edge nodes.
        if ($d -ne 'shared' -and -not (Test-Product "products_${d}_nsx_edge" $Domain)) { $keys = @($keys | Where-Object { $_ -notmatch '_nsx_en\d$' }) }
        $found = @(); $missing = @()
        if ($keys.Count) {
            $az1 = Get-Addresses $keys; $found += $az1.Found; $missing += $az1.Missing
            $az2Keys = @($keys | ForEach-Object { $k = Get-Az2Keys $_; if ($k -is [array]) { $k[0] } else { $k } } | Where-Object { $_ })
            if ($az2Keys.Count) { $az2 = Get-Addresses $az2Keys; $found += $az2.Found; $missing += $az2.Missing }
        }
        $found = @(Join-ConsecutiveIP @($found | Select-Object -Unique))
        $lines = @($found) + @($missing | ForEach-Object { "MISSING: $(Get-KeyLabel $_)" })
        $result.Address = $lines -join "`n"
        $result.Complete = $found.Count -and -not $missing.Count
        $result.Where = @($missing | ForEach-Object { Get-KeyCell $_ } | Select-Object -Unique) -join "`n"
        if (@($keys | Where-Object { $_ -match '^(?:input_)?(?:ip_|fqdn_|subnet_)?(mgmt|wld)_' }).Count) { $result.Domain = $Domain }
        $result.Id = "$($keys -join ',')|$($result.Domain)"
    }
    elseif ($Name -match '^(https://)?[\w*-]+(\.[\w*-]+)*\.(com|io)( [\w.*-]+)*$') { $result.Address = ($Name -replace '^https://', '') -replace ' ', "`n"; $result.Complete = $true }
    $Script:Resolved[$id] = $result
    return $result
}
function Get-KeyLabel([string]$Key) { return (($Key -replace '^(input_|ip_|fqdn_|subnet_)+', '') -replace '_ip$', '' -replace '_', ' ') }

function Get-RuleDomains($Rule) {
    # A rule with an address per domain gives a row per domain; otherwise one row for the whole environment.
    $perDomain = $false
    foreach ($side in 'source', 'destination') {
        $endpoint = $Script:Rules.endpoints.($Rule.$side); $keys = $Rule."${side}AddressKeys"
        if (-not $keys) { $keys = $endpoint.addressKeys }
        if ($keys.mgmt -or $keys.wld -or @($endpoint.workbookNames | Where-Object { $_ -match '^(input_)?(mgmt|wld)_' }).Count) { $perDomain = $true }
    }
    if (-not $perDomain) { return 'Shared' }
    if ($Script:HasWorkload) { return 'Mgmt', 'Wld' }
    return 'Mgmt'
}
#endregion

#region ---------- Merge ----------
function Join-Unique($Values, [string]$Separator = "`n") { return (@($Values | Where-Object { $_ } | Select-Object -Unique) -join $Separator) }

function Get-PortOrder([string]$Port) { $n = 0; if ([int]::TryParse(($Port -replace '\D.*$', ''), [ref]$n)) { return $n }; return 99999 }

function Merge-Rows($Rows, [string]$Column) {
    # Joins rows that differ only in one column.
    $columns = 'Status', 'Domain', 'SourceId', 'DestinationId', 'Protocol', 'Port', 'Period', 'Condition', 'Purpose', 'Remarks', 'Product' | Where-Object { $_ -ne $Column }
    $groups = [ordered]@{}
    foreach ($row in $Rows) {
        $key = (@($columns | ForEach-Object { $row.$_ }) -join '|')
        if (-not $groups.Contains($key)) { $groups[$key] = New-Object System.Collections.Generic.List[object] }
        $groups[$key].Add($row)
    }
    foreach ($group in $groups.Values) {
        $first = $group[0]
        $first.$Column = Join-Unique ($group | ForEach-Object { $_.$Column } | Sort-Object { Get-PortOrder $_ }, { $_ }) ', '
        $first.RuleIds = Join-Unique ($group | ForEach-Object { $_.RuleIds -split "`n" })
        $first
    }
}
#endregion

#region ---------- Write the .xlsx ----------
function ConvertTo-CellText([string]$Text) {
    $clean = $Text -replace '[\x00-\x08\x0B\x0C\x0E-\x1F]', ''
    if ($clean.Length -gt 32767) { $clean = $clean.Substring(0, 32764) + '...' }   # Excel's limit for a cell
    return [System.Security.SecurityElement]::Escape($clean)
}
function ConvertTo-ColumnName([int]$Number) { $name = ''; while ($Number -gt 0) { $Number--; $name = [string][char](65 + $Number % 26) + $name; $Number = [math]::Floor($Number / 26) }; return $name }

function New-SheetXml($Sheet) {
    # Rows are arrays of values. A value is text, a number or @{ Text; Style }. Styles are in $StylesXml.
    $xml = New-Object System.Text.StringBuilder
    [void]$xml.Append("<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><worksheet xmlns=""$MainNs""><sheetPr><pageSetUpPr fitToPage=""1""/></sheetPr><sheetViews><sheetView showGridLines=""0"" workbookViewId=""0"">")
    if ($Sheet.HeaderRow) { [void]$xml.Append("<pane ySplit=""1"" topLeftCell=""A2"" activePane=""bottomLeft"" state=""frozen""/>") }
    [void]$xml.Append('</sheetView></sheetViews><cols>')
    for ($i = 0; $i -lt $Sheet.Widths.Count; $i++) { [void]$xml.Append("<col min=""$($i + 1)"" max=""$($i + 1)"" width=""$($Sheet.Widths[$i])"" customWidth=""1""/>") }
    [void]$xml.Append('</cols><sheetData>')
    $r = 0
    foreach ($row in $Sheet.Rows) {
        $r++; $c = 0
        [void]$xml.Append("<row r=""$r"">")
        foreach ($value in $row) {
            $c++
            $style = if ($Sheet.HeaderRow -and $r -eq 1) { 2 } elseif ($Sheet.HeaderRow) { 1 } else { 0 }
            if ($value -is [hashtable]) { $style = $value.Style; $value = $value.Text }
            $ref = "$(ConvertTo-ColumnName $c)$r"
            if ($value -is [int]) { [void]$xml.Append("<c r=""$ref"" s=""$style""><v>$value</v></c>") }
            elseif ("$value" -ne '') { [void]$xml.Append("<c r=""$ref"" s=""$style"" t=""inlineStr""><is><t xml:space=""preserve"">$(ConvertTo-CellText $value)</t></is></c>") }
            else { [void]$xml.Append("<c r=""$ref"" s=""$style""/>") }
        }
        [void]$xml.Append('</row>')
    }
    [void]$xml.Append('</sheetData>')
    if ($Sheet.HeaderRow) { [void]$xml.Append("<autoFilter ref=""A1:$(ConvertTo-ColumnName $Sheet.Widths.Count)$r""/>") }
    [void]$xml.Append('<pageMargins left="0.4" right="0.4" top="0.5" bottom="0.5" header="0.3" footer="0.3"/><pageSetup paperSize="8" orientation="landscape" fitToHeight="0"/></worksheet>')
    return $xml.ToString()
}

# Cell styles: 0 text, 1 table cell, 2 table header, 3 title, 4 heading, 5 green, 6 yellow, 7 orange
$StylesXml = @"
<?xml version="1.0" encoding="UTF-8" standalone="yes"?><styleSheet xmlns="$MainNs">
<fonts count="4"><font><sz val="10"/><name val="Calibri"/></font><font><b/><sz val="10"/><color rgb="FFFFFFFF"/><name val="Calibri"/></font><font><b/><sz val="16"/><name val="Calibri"/></font><font><b/><sz val="12"/><name val="Calibri"/></font></fonts>
<fills count="6"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill><fill><patternFill patternType="solid"><fgColor rgb="FF1F3A5F"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFDDEFDD"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFFF2C4"/></patternFill></fill><fill><patternFill patternType="solid"><fgColor rgb="FFFAD9B8"/></patternFill></fill></fills>
<borders count="2"><border/><border><left style="thin"><color rgb="FFD0D0D0"/></left><right style="thin"><color rgb="FFD0D0D0"/></right><top style="thin"><color rgb="FFD0D0D0"/></top><bottom style="thin"><color rgb="FFD0D0D0"/></bottom></border></borders>
<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>
<cellXfs count="8">
<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf>
<xf numFmtId="0" fontId="0" fillId="0" borderId="1" xfId="0" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="1" fillId="2" borderId="1" xfId="0" applyFont="1" applyFill="1" applyBorder="1" applyAlignment="1"><alignment vertical="center" wrapText="1"/></xf>
<xf numFmtId="0" fontId="2" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="3" fillId="0" borderId="0" xfId="0" applyFont="1"/>
<xf numFmtId="0" fontId="0" fillId="3" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="4" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
<xf numFmtId="0" fontId="0" fillId="5" borderId="1" xfId="0" applyFill="1" applyBorder="1" applyAlignment="1"><alignment horizontal="left" vertical="top" wrapText="1"/></xf>
</cellXfs></styleSheet>
"@

function Write-Xlsx([string]$Path, $Sheets) {
    $types = ''; $list = ''; $rels = ''; $filters = ''; $files = [ordered]@{}
    $n = 0
    foreach ($sheet in $Sheets) {
        $n++
        $types += "<Override PartName=""/xl/worksheets/sheet$n.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml""/>"
        $list += "<sheet name=""$($sheet.Name)"" sheetId=""$n"" r:id=""rId$n""/>"
        $rels += "<Relationship Id=""rId$n"" Type=""$RelNs/worksheet"" Target=""worksheets/sheet$n.xml""/>"
        if ($sheet.HeaderRow) {
            $filters += "<definedName name=""_xlnm._FilterDatabase"" localSheetId=""$($n - 1)"" hidden=""1"">'$($sheet.Name)'!`$A`$1:`$$(ConvertTo-ColumnName $sheet.Widths.Count)`$$($sheet.Rows.Count)</definedName>"
            $filters += "<definedName name=""_xlnm.Print_Titles"" localSheetId=""$($n - 1)"">'$($sheet.Name)'!`$1:`$1</definedName>"
        }
        $files["xl/worksheets/sheet$n.xml"] = New-SheetXml $sheet
    }
    $head = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    $relType = 'http://schemas.openxmlformats.org/package/2006/relationships'
    $files['[Content_Types].xml'] = "$head<Types xmlns=""http://schemas.openxmlformats.org/package/2006/content-types""><Default Extension=""rels"" ContentType=""application/vnd.openxmlformats-package.relationships+xml""/><Default Extension=""xml"" ContentType=""application/xml""/><Override PartName=""/xl/workbook.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml""/><Override PartName=""/xl/styles.xml"" ContentType=""application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml""/>$types</Types>"
    $files['_rels/.rels'] = "$head<Relationships xmlns=""$relType""><Relationship Id=""rId1"" Type=""$RelNs/officeDocument"" Target=""xl/workbook.xml""/></Relationships>"
    $files['xl/workbook.xml'] = "$head<workbook xmlns=""$MainNs"" xmlns:r=""$RelNs""><sheets>$list</sheets><definedNames>$filters</definedNames></workbook>"
    $files['xl/_rels/workbook.xml.rels'] = "$head<Relationships xmlns=""$relType"">$rels<Relationship Id=""rId$($n + 1)"" Type=""$RelNs/styles"" Target=""styles.xml""/></Relationships>"
    $files['xl/styles.xml'] = $StylesXml
    $zip = [System.IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        foreach ($file in $files.Keys) {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($file).Open(), (New-Object System.Text.UTF8Encoding($false)))
            try { $writer.Write($files[$file]) } finally { $writer.Dispose() }
        }
    }
    finally { $zip.Dispose() }
}
#endregion

#region ---------- Main ----------
if (-not $RulesPath) { $RulesPath = Join-Path (Join-Path $PSScriptRoot 'firewall') 'vcf-9.1-firewall-rules.json' }
$Script:Rules = [IO.File]::ReadAllText((Resolve-Path -LiteralPath $RulesPath).ProviderPath) | ConvertFrom-Json
if (-not $PSBoundParameters.ContainsKey('CustomRulesPath')) {
    $CustomRulesPath = Join-Path (Split-Path (Resolve-Path -LiteralPath $RulesPath).ProviderPath) 'custom-firewall-rules.json'
    if (-not (Test-Path -LiteralPath $CustomRulesPath)) { $CustomRulesPath = '' }
}
$custom = if ($CustomRulesPath) { Merge-CustomRules $Script:Rules $CustomRulesPath }
$productKeys = @($Script:Rules.workbook.productKeys.PSObject.Properties.Name)
foreach ($key in @($IncludeProduct) + @($ExcludeProduct)) { if ($key -notin $productKeys) { throw "Unknown product '$key'. Known products: $($productKeys -join ', ')" } }

$warnings = New-Object System.Collections.Generic.List[string]
foreach ($id in $custom.Unknown) { $warnings.Add("The correction for rule $id is not used, because the port list has no rule with that id.") }
$Script:Resolved = @{}
Open-Workbook $WorkbookPath
try {
    if (-not $Script:SheetFiles.ContainsKey($AclSheet)) { throw "The workbook has no '$AclSheet' sheet. Is this the VCF 9.1.1 / 9.1.2 Planning and Preparation Workbook?" }
    Read-AclSheet
    $Script:VcfaRuntimeCell = Find-NotedCell 'Deploy Management Domain' 'VCF services runtime for VCF Automation'
    if ((Get-Acl 'products_sddc_manager') -ne 'Included') { throw "The '$AclSheet' sheet has no calculated values. Open the workbook in Excel, save it and try again." }

    $option = Get-Name 'vcf_granular_option_chosen'
    if ((Get-Name 'mgmt_domain_deployment_type_chosen') -notlike '*Cloud Foundation*') { throw 'Only workbooks for VMware Cloud Foundation are supported.' }
    $Script:UsesInstaller = $option -match '^Deploy (a new VCF fleet|a VCF Instance|deferred components)'
    $Script:HasWorkload = (Get-Name 'wld_domain_result') -eq 'Included'
    $Script:Deferred = (Get-Name 'mgmt_domain_ops_automation_later_chosen') -eq 'Selected'
    $Script:Stretched = @{ mgmt = (Get-Name 'mgmt_stretched_cluster_result') -eq 'Included'; wld = $Script:HasWorkload -and (Get-Name 'wld_stretched_cluster_result') -eq 'Included' }
    $Script:Products = Get-ProductChoices $productKeys

    # One entry per rule, domain, protocol and port
    $entries = New-Object System.Collections.Generic.List[object]
    $internal = 0
    foreach ($rule in $Script:Rules.rules) {
        if ($rule.scope -ne 'network') { $internal++; continue }
        foreach ($domain in (Get-RuleDomains $rule)) {
            $condition = Get-RuleCondition $rule $domain
            if (-not $condition) { continue }
            $source = Resolve-Endpoint $rule.source $domain $rule.sourceAddressKeys
            $destination = Resolve-Endpoint $rule.destination $domain $rule.destinationAddressKeys
            $remarks = Join-Unique (@($rule.note) + @($source, $destination | Where-Object { $_.Verify } | ForEach-Object { $_.Note }))
            $ports = if (@($rule.ports).Count) { $rule.ports } elseif ($rule.protocols -contains 'ESP') { 'n/a' } else { 'see Remarks' }
            foreach ($protocol in $rule.protocols) {
                foreach ($port in $ports) {
                    $entries.Add([pscustomobject]@{ Domain = $domain; Source = $source; Destination = $destination; Protocol = $protocol; Port = "$port"; Open = $condition.Open; Deployment = $condition.Deployment; Remarks = $remarks; Purpose = $rule.purpose; Product = $rule.product; RuleId = $rule.id })
                }
            }
        }
    }

    # The same endpoint has several names; use the one that occurs most
    $label = @{}
    foreach ($group in ($entries | ForEach-Object { $_.Source; $_.Destination } | Group-Object Id)) {
        $name = ($group.Group | Group-Object Name | Sort-Object @{ Expression = 'Count'; Descending = $true }, Name | Select-Object -First 1).Name
        $label[$group.Name] = $name -creplace '\s+(Management )?IP address(es)?$', '' -replace '\s+Management$', ''
    }

    # The same flow occurs under several products. It is needed as soon as one of them needs it without a condition.
    $rows = foreach ($group in ($entries | Group-Object { $_.Domain, $_.Source.Id, $_.Destination.Id, $_.Protocol, $_.Port -join '|' })) {
        $all = @($group.Group)
        $certain = @($all | Where-Object { -not $_.Open -and -not $_.Remarks }); $applies = @($all | Where-Object { -not $_.Open })
        $status = if ($certain.Count) { 'Required' } elseif ($applies.Count) { 'Check' } else { 'Decide' }
        $basis = if ($certain.Count) { $certain } elseif ($applies.Count) { $applies } else { $all }
        $first = $all[0]
        [pscustomobject]@{
            Status = $status; Domain = $first.Domain; SourceId = $first.Source.Id; DestinationId = $first.Destination.Id
            Source = $label[$first.Source.Id]; SourceAddress = $first.Source.Address; Destination = $label[$first.Destination.Id]; DestinationAddress = $first.Destination.Address
            Protocol = $first.Protocol; Port = $first.Port
            Period = if (@($basis | Where-Object { -not $_.Deployment }).Count) { 'Permanent' } else { 'Deployment only' }
            Condition = if ($status -eq 'Decide') { Join-Unique ($all | ForEach-Object { $_.Open }) "`nOR " } else { '' }
            Purpose = Join-Unique ($all | ForEach-Object { $_.Purpose } | Sort-Object); Remarks = Join-Unique ($basis | ForEach-Object { $_.Remarks }); Product = Join-Unique ($all | ForEach-Object { $_.Product } | Sort-Object)
            Addresses = if ($first.Source.Complete -and $first.Destination.Complete) { 'Complete' } else { 'Fill in' }
            RuleIds = Join-Unique ($all | ForEach-Object { $_.RuleId })
        }
    }
    $rows = @(Merge-Rows (Merge-Rows $rows 'Port') 'Protocol')
    $order = @{ Required = 0; Check = 1; Decide = 2; Mgmt = 0; Wld = 1; Shared = 2 }
    $rows = @($rows | Sort-Object { $order[$_.Status] }, { $order[$_.Domain] }, Source, Destination, Protocol, { Get-PortOrder $_.Port }, Port)

    # Endpoints that are used
    $endpoints = @($entries | ForEach-Object { $_.Source; $_.Destination } | Group-Object Id | ForEach-Object {
            $e = $_.Group[0]
            [pscustomobject]@{ Name = $label[$_.Name]; Id = $_.Name; Domain = $e.Domain; Type = $e.Type; Address = $e.Address; Complete = $e.Complete; Where = $e.Where; Note = $e.Note; Aliases = Join-Unique ($_.Group | ForEach-Object { $_.Name } | Sort-Object) }
        } | Sort-Object @{ Expression = 'Complete' }, @{ Expression = { $_.Type -ne 'workbook' } }, Name, Domain)

    # Choices that deserve a second look
    foreach ($key in $productKeys) {
        if ($Script:Products[$key].Shared -or $key -in $ExcludeProduct) { continue }
        foreach ($p in $Script:Rules.endpoints.PSObject.Properties) {
            $e = $p.Value
            if ($e.type -ne 'workbook' -or $e.product -ne $key) { continue }
            $filled = @(@($e.addressKeys.shared) + @($e.addressKeys.mgmt) + @($e.workbookNames) | Where-Object { $_ -and (Get-KeyValue $_) })
            if ($filled.Count) { $warnings.Add("$key is Excluded, but the workbook has an address for it ($(Get-KeyCell $filled[0])). Use -IncludeProduct $key if it is deployed."); break }
        }
    }
    if ((Get-Name 'cluster_result') -eq 'Included') { $warnings.Add("The workbook adds a cluster ('Deploy Cluster'). Its hosts and networks are not in this overview.") }
    if ((Get-Name 'wld_multirack_result') -eq 'Included') { $warnings.Add('The workload domain has several racks. Only the networks of the first rack are in this overview.') }
    if ((Get-Name 'mgmt_dual_stack_networking_chosen') -eq 'Selected') { $warnings.Add('Dual stack is selected. This overview has only the IPv4 addresses.') }
    $missing = @($endpoints | Where-Object { $_.Address -match 'MISSING:' })
    if ($missing.Count) { $warnings.Add("$($missing.Count) endpoint(s) miss an address that belongs in the workbook. See MISSING on the Endpoints sheet.") }
    $domainName = Get-Name 'input_mgmt_sddc_domain'
    $version = Get-Name 'vcf_version_chosen'
}
finally { $Script:Zip.Dispose() }

$domainText = @{ Mgmt = 'Management'; Wld = 'Workload'; Shared = 'Shared' }
$statusStyle = @{ Required = 5; Check = 7; Decide = 6 }
$addressCell = { param($text) if ($text -match 'MISSING:|TO FILL IN:') { @{ Text = $text; Style = 7 } } else { $text } }

$ruleRows = New-Object System.Collections.Generic.List[object]
$ruleRows.Add(@('No.', 'Status', 'Domain', 'Source', 'Source address', 'Destination', 'Destination address', 'Protocol', 'Port', 'Period', 'Condition', 'Purpose', 'Remarks', 'Addresses', 'Product', 'Rule IDs'))
$n = 0
foreach ($r in $rows) {
    $n++
    $ruleRows.Add(@($n, @{ Text = $r.Status; Style = $statusStyle[$r.Status] }, $domainText[$r.Domain], $r.Source, (& $addressCell $r.SourceAddress), $r.Destination, (& $addressCell $r.DestinationAddress), $r.Protocol, $r.Port, $r.Period, $r.Condition, $r.Purpose, $r.Remarks, $r.Addresses, $r.Product, $r.RuleIds))
}

$conditionRows = New-Object System.Collections.Generic.List[object]
$conditionRows.Add(@('Condition', 'Rules', 'Applies? (yes / no)', 'Rule numbers'))
$byCondition = @{}
for ($i = 0; $i -lt $rows.Count; $i++) {
    if ($rows[$i].Status -ne 'Decide') { continue }
    foreach ($text in @($rows[$i].Condition -split "`nOR | AND " | Select-Object -Unique)) { if (-not $byCondition.ContainsKey($text)) { $byCondition[$text] = @() }; $byCondition[$text] += $i + 1 }
}
foreach ($text in ($byCondition.Keys | Sort-Object)) { $conditionRows.Add(@($text, [int]$byCondition[$text].Count, '', ($byCondition[$text] -join ', '))) }

$endpointRows = New-Object System.Collections.Generic.List[object]
$endpointRows.Add(@('Endpoint', 'Domain', 'Address', 'Fill in at', 'Type', 'Note', 'Names used by Broadcom'))
$typeText = @{ workbook = 'In the workbook'; manual = 'Part of VCF, not in the workbook'; external = 'Outside VCF'; cluster = 'Inside a cluster'; loopback = 'Inside an appliance' }
foreach ($e in $endpoints) { $endpointRows.Add(@($e.Name, $domainText[$e.Domain], (& $addressCell $e.Address), $e.Where, $typeText[$e.Type], $e.Note, $e.Aliases)) }

$count = @{}; foreach ($s in 'Required', 'Check', 'Decide') { $count[$s] = @($rows | Where-Object { $_.Status -eq $s }).Count }
$incomplete = @($rows | Where-Object { $_.Addresses -ne 'Complete' }).Count
$yesNo = { param($v) if ($v) { 'Yes' } else { 'No' } }
$h = { param($text) , @(@{ Text = $text; Style = 4 }) }
$summary = New-Object System.Collections.Generic.List[object]
$summary.Add(@(@{ Text = "Firewall rules for VCF $($Script:Rules.vcfVersion)"; Style = 3 }))
$summary.Add(@('Management domain', "$domainName"))
$summary.Add(@('Workbook', (Split-Path $WorkbookPath -Leaf)))
$summary.Add(@('VCF version', "$version"))
$summary.Add(@('Deployment option', "$option"))
$summary.Add(@('Generated', "$(Get-Date -Format 'yyyy-MM-dd HH:mm') (New-VcfFirewallOverview.ps1 $ScriptVersion)"))
$summary.Add(@('Ports', "$($Script:Rules.source.name), retrieved $($Script:Rules.source.retrieved)"))
$summary.Add(@('Own rules', $(if ($custom) { "$($custom.Rules) rules, $($custom.Corrections) corrections and $($custom.Endpoints) addresses from $(Split-Path $CustomRulesPath -Leaf)" } else { 'None' })))
$summary.Add(@('Workload domain included', (& $yesNo $Script:HasWorkload)))
$summary.Add(@('Stretched cluster', "Management: $(& $yesNo $Script:Stretched.mgmt); workload: $(& $yesNo $Script:Stretched.wld)"))
$summary.Add(@())
$summary.Add((& $h 'Rules'))
$summary.Add(@(@{ Text = 'Required'; Style = 5 }, $count.Required, 'Applies according to the workbook.'))
$summary.Add(@(@{ Text = 'Check'; Style = 7 }, $count.Check, 'Applies, but the port or an endpoint is uncertain. See Remarks.'))
$summary.Add(@(@{ Text = 'Decide'; Style = 6 }, $count.Decide, 'Applies only if the condition is true. The workbook cannot tell; see the Conditions sheet.'))
$summary.Add(@(@{ Text = 'Address to fill in'; Style = 7 }, $incomplete, 'Rules, of any status, with an address that is not complete. See the Endpoints sheet.'))
$summary.Add(@())
$summary.Add((& $h 'Warnings'))
if ($warnings.Count) { foreach ($w in $warnings) { $summary.Add(@($w)) } } else { $summary.Add(@('None')) }
$summary.Add(@())
$summary.Add((& $h 'Products'))
$summary.Add(@('Product', 'Management', 'Workload', 'ACL sheet', 'Based on' | ForEach-Object { @{ Text = $_; Style = 2 } }))
foreach ($key in $productKeys) {
    if (-not $Script:Rules.workbook.productKeys.$key.usedInConditions) { continue }
    $p = $Script:Products[$key]
    $summary.Add(@($key, (& $yesNo $p.Mgmt), (& $yesNo $p.Wld), "$($p.Acl)", $p.Basis | ForEach-Object { @{ Text = $_; Style = 1 } }))
}
$summary.Add(@())
$summary.Add((& $h 'How to read this overview'))
foreach ($text in @(
        "Rules inside one appliance or cluster ($internal in the port list) are left out."
        'Traffic between two hosts in the same subnet does not cross a firewall, but is listed.'
        'A rule between two components with an address per domain is listed within each domain, not between the management and the workload domain.'
        'For ESX, vMotion and vSAN the host addresses or the pool are listed. The subnet is used when those are not filled in.'
        'Additional racks, additional clusters and disaster recovery sites in the workbook are not covered.'
        'The conditions and the link between ports and workbook values are an interpretation, not a statement by Broadcom. Review the overview before use.')) { $summary.Add(@($text)) }

if (-not (Test-Path -LiteralPath $OutputFolder)) { [void](New-Item -ItemType Directory -Path $OutputFolder) }
$prefix = if ($domainName) { $domainName -replace '[^\w.-]', '_' } else { 'vcf' }
$base = Join-Path (Resolve-Path -LiteralPath $OutputFolder).ProviderPath "$prefix-firewall-$(Get-Date -Format 'yyyyMMdd-HHmmss')"
$file = "$base.xlsx"; $i = 1
while (Test-Path -LiteralPath $file) { $i++; $file = "$base-$i.xlsx" }
Write-Xlsx $file @(
    @{ Name = 'Summary'; Rows = $summary; Widths = 34, 14, 14, 14, 90 }
    @{ Name = 'Rules'; HeaderRow = $true; Rows = $ruleRows; Widths = 6, 10, 13, 26, 30, 26, 30, 10, 18, 13, 32, 40, 36, 11, 20, 27 }
    @{ Name = 'Conditions'; HeaderRow = $true; Rows = $conditionRows; Widths = 60, 8, 20, 80 }
    @{ Name = 'Endpoints'; HeaderRow = $true; Rows = $endpointRows; Widths = 36, 13, 36, 40, 30, 60, 50 }
)

foreach ($w in $warnings) { Write-Host "  [WARN] $w" -ForegroundColor Yellow }
Write-Host "  $($rows.Count) rules: $($count.Required) required, $($count.Check) to check, $($count.Decide) to decide; $incomplete with an address to fill in."
Write-Host "  $file"
[pscustomobject]@{ File = $file; Rules = $rows; Endpoints = $endpoints; Products = $Script:Products; Warnings = @($warnings) }
#endregion
