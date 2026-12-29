#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Compares changed lists with a copy of the real port list, without a network connection. All changes are fictional.

BeforeAll {
    $Root = Split-Path $PSScriptRoot -Parent
    $ScriptFile = Join-Path $Root 'Update-VcfFirewallRules.ps1'
    $RealRules = Join-Path (Join-Path $Root 'firewall') 'vcf-9.1-firewall-rules.json'

    function New-Listing([hashtable]$Values) {
        $listing = @{ id = 'new-1'; product = 'NSX'; releases = @('9.1.0'); source = 'NSX Manager'; destination = 'NSX Manager'; port = '443'; protocol = 'TCP'; purpose = 'Test'; status = 'PUBLISHED'; active = 'true' }
        foreach ($key in $Values.Keys) { $listing[$key] = $Values[$key] }
        [pscustomobject]$listing
    }
    function Invoke-Update {
        # Writes the port list back as a Broadcom list, lets -Edit change it, and runs the update on a copy.
        param([scriptblock]$Edit = { }, [hashtable]$Parameters = @{ Confirm = $false }, [string]$Custom, [string]$Retrieved)
        $folder = Join-Path $TestDrive ([guid]::NewGuid().ToString())
        [void](New-Item -ItemType Directory -Path $folder)
        $rulesFile = Join-Path $folder 'rules.json'
        Copy-Item -LiteralPath $RealRules -Destination $rulesFile
        if ($Custom) { [IO.File]::WriteAllText((Join-Path $folder 'custom-firewall-rules.json'), $Custom) }
        $rules = [IO.File]::ReadAllText($rulesFile) | ConvertFrom-Json
        $listings = New-Object System.Collections.Generic.List[object]
        foreach ($r in $rules.rules) {
            $listings.Add((New-Listing @{
                        id = $r.id; product = $r.product; releases = $r.releases; source = $r.source; destination = $r.destination
                        port = $(if ($r.ports.Count) { $r.ports -join ', ' } else { 'user-configurable' }); protocol = $(if ($r.application) { $r.application } else { $r.protocols -join '/' })
                        purpose = $(if ($r.purpose) { $r.purpose } else { '-' })
                    }))
        }
        & $Edit $listings
        if (-not $Retrieved) { $Retrieved = $rules.source.retrieved }
        $listFile = Join-Path $folder 'list.json'
        [IO.File]::WriteAllText($listFile, (@{ vcfVersion = '9.1'; retrieved = $Retrieved; listings = $listings.ToArray() } | ConvertTo-Json -Depth 5))
        $result = & $ScriptFile -RulesPath $rulesFile -InputPath $listFile @Parameters 6>$null
        $text = [IO.File]::ReadAllText($rulesFile) -replace "`r`n", "`n"
        $result | Add-Member -NotePropertyMembers @{ File = $rulesFile; Text = $text; Rules = ($text | ConvertFrom-Json) } -PassThru
    }
    function Get-Rule($Result, [string]$Id) { $Result.Rules.rules | Where-Object { $_.id -eq $Id } }
    function Get-Listing($List, [string]$Id) { $List | Where-Object { $_.id -eq $Id } }
    $RealText = [IO.File]::ReadAllText($RealRules) -replace "`r`n", "`n"
}

Describe 'Update-VcfFirewallRules' {
    It 'changes nothing when the list is the same' {
        $result = Invoke-Update
        $result.Added.Count + $result.Changed.Count + $result.Removed.Count | Should -Be 0
        $result.Written | Should -BeFalse
    }
    It 'changes only the date in the file when only the date differs' {
        $result = Invoke-Update -Retrieved '2030-01-02'
        $result.Written | Should -BeTrue
        $result.Text -ceq ($RealText -replace '"retrieved": "[\d-]+"', '"retrieved": "2030-01-02"') | Should -BeTrue
    }
    It 'reads the notations of Broadcom: <Port> <Protocol>' -TestCases @(
        @{ Port = 'Type 8, Code 0'; Protocol = 'ICMP'; Ports = @('type 8 code 0'); Protocols = @('ICMP') }
        @{ Port = '389 / 636 / 3268'; Protocol = 'TCP and UDP'; Ports = @('389', '636', '3268'); Protocols = @('TCP', 'UDP') }
        @{ Port = '44500 to 44502'; Protocol = 'TCP, UDP'; Ports = @('44500-44502'); Protocols = @('TCP', 'UDP') }
        @{ Port = '3260 (iSCSI) 2049 (NFS)'; Protocol = 'TCP'; Ports = @('3260', '2049'); Protocols = @('TCP') }
        @{ Port = 'Any'; Protocol = 'TCP/UDP'; Ports = @('any'); Protocols = @('TCP', 'UDP') }
        @{ Port = 'N/A'; Protocol = 'ESP (IP protocol 50)'; Ports = @(); Protocols = @('ESP') }
        @{ Port = '49152/65535'; Protocol = 'TCP'; Ports = @('49152-65535'); Protocols = @('TCP') }
        @{ Port = 'Standard NFS ports'; Protocol = 'NFS'; Ports = @(); Protocols = @('TCP'); Application = 'NFS'; Note = "*no port number: 'Standard NFS ports'*" }
        @{ Port = '443'; Protocol = 'QUIC'; Ports = @('443'); Protocols = @('TCP'); Application = 'QUIC'; Note = '*TCP is assumed*' }
        @{ Port = '1514'; Protocol = 'TLS/TCP'; Ports = @('1514'); Protocols = @('TCP'); Application = 'TLS/TCP' }
    ) {
        param($Port, $Protocol, $Ports, $Protocols, $Application, $Note = '*')
        $rule = Get-Rule (Invoke-Update { param($l) $l.Add((New-Listing @{ port = $Port; protocol = $Protocol })) }) 'new-1'
        $rule.ports -join '|' | Should -BeExactly ($Ports -join '|')
        $rule.protocols -join '|' | Should -BeExactly ($Protocols -join '|')
        $rule.application | Should -Be $Application
        $rule.note | Should -BeLike $Note
    }
    It 'gives a new rule the condition of its neighbours and marks it for review' {
        $result = Invoke-Update { param($l) $l.Add((New-Listing @{ source = 'nsx edge nodes '; destination = 'External  Routing Peers'; port = '1' })) }
        $rule = Get-Rule $result 'new-1'
        $rule.source | Should -BeExactly 'NSX Edge nodes'
        $rule.condition.when | Should -Be 'BFD with external routers is used'
        $rule.note | Should -BeLike 'Review: new in the Broadcom list*'
        $result.Review.id | Should -Contain 'new-1'
        $result.Rules.source.ruleCount | Should -Be $result.Rules.rules.Count
        $result.Rules.workbook.productKeys.products_nsx_manager.ownRules | Should -Be 60
        $at = [array]::IndexOf(@($result.Rules.rules.id), 'new-1')
        $result.Rules.rules[$at - 1].destination | Should -Be 'External Routing Peers'
    }
    It 'adds a new endpoint without a link to the workbook' {
        $result = Invoke-Update { param($l) $l.Add((New-Listing @{ destination = 'Test "endpoint"' })) }
        $result.NewEndpoints | Should -Be 'Test "endpoint"'
        $result.Rules.endpoints.'Test "endpoint"'.verify | Should -BeTrue
        (Get-Rule $result 'new-1').condition.allProducts | Should -Be 'products_nsx_manager'
    }
    It 'takes a changed port and keeps the work of this project' {
        $result = Invoke-Update { param($l) (Get-Listing $l '6a1656049044725e5fb7c322').port = '3785' }
        $rule = Get-Rule $result '6a1656049044725e5fb7c322'
        $rule.ports | Should -Be '3785'
        $rule.sourceAddressKeys.mgmt | Should -Be 'subnet_mgmt_host_overlay'
        $rule.condition.anyProducts.Count | Should -Be 2
        $rule.note | Should -BeNullOrEmpty
        $result.Changed[0].Differences.Field | Should -Be 'ports'
    }
    It 'marks a changed endpoint, and a changed port when there is a note' {
        $result = Invoke-Update { param($l)
            (Get-Listing $l '6a1656049044725e5fb7c322').source = 'NSX Manager'
            (Get-Listing $l '6a06c7ec9044725e5fb7c26f').port = '443'
        }
        $moved = Get-Rule $result '6a1656049044725e5fb7c322'
        $moved.note | Should -BeLike "Review: changed by Broadcom*source was 'Host Transport Node'*"
        $moved.PSObject.Properties.Name | Should -Not -Contain 'sourceAddressKeys'
        $moved.destinationAddressKeys.mgmt | Should -Be 'subnet_mgmt_edge_overlay'
        (Get-Rule $result '6a06c7ec9044725e5fb7c26f').note | Should -BeLike 'Broadcom lists 433*Review: changed by Broadcom*'
    }
    It 'keeps the rules that Broadcom does not have' {
        $result = Invoke-Update -Edit { param($List) (Get-Listing $List '6a02fd434aec70d0faf927d4').port = '2222' }
        $result.Written | Should -BeTrue
        $result.Rules.additionalRules.id | Should -Contain 'added-sftp-sddc-manager'
        $start = $RealText.IndexOf('"additionalRules"')
        $result.Text.Substring($result.Text.IndexOf('"additionalRules"')) | Should -BeExactly $RealText.Substring($start)
    }
    It 'recognises a rule that has a new id' {
        $result = Invoke-Update { param($l) (Get-Listing $l '6a1656049044725e5fb7c321').id = 'renumbered' }
        $result.Added.Count + $result.Removed.Count | Should -Be 0
        $result.Changed[0].Differences.Field | Should -Be 'id'
        (Get-Rule $result 'renumbered').sourceAddressKeys.mgmt | Should -Be 'subnet_mgmt_edge_overlay'
    }
    It 'removes rules, and rules that are no longer published' {
        $result = Invoke-Update { param($l)
            [void]$l.Remove((Get-Listing $l '6a1656039044725e5fb7c30b'))
            (Get-Listing $l '6a1656049044725e5fb7c318').status = 'DRAFT'
        }
        $result.Removed.id | Sort-Object | Should -Be @('6a1656039044725e5fb7c30b', '6a1656049044725e5fb7c318')
        Get-Rule $result '6a1656039044725e5fb7c30b' | Should -BeNullOrEmpty
        ([IO.File]::ReadAllText(($result.File -replace '\.json$', '.previous.json')) -replace "`r`n", "`n") -ceq $RealText | Should -BeTrue
    }
    It 'writes nothing with -WhatIf' {
        $result = Invoke-Update { param($l) $l.Add((New-Listing @{})) } -Parameters @{ WhatIf = $true }
        $result.Added.Count | Should -Be 1
        $result.Written | Should -BeFalse
        $result.Text -ceq $RealText | Should -BeTrue
        Get-ChildItem (Split-Path $result.File) | Should -HaveCount 2
    }
    It 'refuses a list that looks incomplete, unless -Force' {
        $edit = { param($l) foreach ($x in @($l | Where-Object product -EQ 'NSX')) { [void]$l.Remove($x) } }
        { Invoke-Update $edit } | Should -Throw '*no rules for: NSX*'
        (Invoke-Update $edit -Parameters @{ Confirm = $false; Force = $true }).Removed.Count | Should -Be 59
        { Invoke-Update { param($l) $some = @($l | Group-Object product | ForEach-Object { $_.Group | Select-Object -First 10 }); $l.Clear(); foreach ($x in $some) { $l.Add($x) } } } | Should -Throw '*are not in the new list*'
    }
    It 'leaves out a new product and says so' {
        $result = Invoke-Update { param($l) $l.Add((New-Listing @{ product = 'Something new' })) }
        $result.Added.Count | Should -Be 0
        $result.Warnings | Should -BeLike "*new product, 'Something new', with 1 rules*"
    }
    It 'names corrections that the update affects and leaves the custom file alone' {
        $custom = '{"corrections": [{"id": "6a1656039044725e5fb7c30b", "exclude": true}, {"id": "6a1656049044725e5fb7c319", "exclude": true}]}'
        $result = Invoke-Update { param($l) [void]$l.Remove((Get-Listing $l '6a1656039044725e5fb7c30b')) } -Custom $custom
        @($result.Warnings -like 'You have a correction*').Count | Should -Be 1
        [IO.File]::ReadAllText((Join-Path (Split-Path $result.File) 'custom-firewall-rules.json')) | Should -BeExactly $custom
    }
}
