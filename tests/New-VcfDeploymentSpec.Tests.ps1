#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Runs the script with -Offline against a generated workbook with fictional data; nothing connects to a network.

BeforeAll {
    . (Join-Path $PSScriptRoot 'TestWorkbook.ps1')
    $ScriptFile = Join-Path (Split-Path $PSScriptRoot -Parent) 'New-VcfDeploymentSpec.ps1'

    function Invoke-SpecScript {
        # Builds a workbook, runs the script on it and returns the script's result object.
        param([hashtable]$Changes = @{}, [hashtable]$Parameters = @{}, [hashtable]$Workbook = @{})
        $folder = Join-Path $TestDrive ([guid]::NewGuid().ToString())
        New-Item -ItemType Directory -Path $folder | Out-Null
        $workbookPath = Join-Path $folder 'workbook.xlsx'
        New-TestWorkbook -Path $workbookPath -Changes $Changes @Workbook
        & $ScriptFile -WorkbookPath $workbookPath -OutputFolder (Join-Path $folder 'out') -Offline @Parameters 6>$null
    }
    function Read-Json([string]$Path) { Get-Content -LiteralPath $Path -Raw | ConvertFrom-Json }
}

Describe 'Installer spec for a new fleet' {
    BeforeAll {
        $result = Invoke-SpecScript -Parameters @{ Task = 'Installer' }
        $spec = Read-Json $result.InstallerSpec
    }

    It 'has no failed checks and only misses the ESX thumbprints' {
        $result.Failed | Should -Be 0
        $result.Missing | Should -Be 4
        $spec.hostSpecs | ForEach-Object { $_.sslThumbprint | Should -BeLike 'MISSING: SSL thumbprint of *' }
    }
    It 'writes the general values' {
        $spec.workflowType | Should -Be 'VCF'
        $spec.sddcId | Should -Be 'test-m01'
        $spec.version | Should -Be '9.1.2.0'
        $spec.ceipEnabled | Should -BeFalse
        $spec.dnsSpec.nameservers | Should -Be @('192.0.2.4', '192.0.2.5')
    }
    It 'splits a CIDR gateway into subnet and gateway' {
        $vmotion = $spec.networkSpecs | Where-Object networkType -EQ 'VMOTION'
        $vmotion.subnet | Should -Be '198.51.100.0/26'
        $vmotion.gateway | Should -Be '198.51.100.1'
        $vmotion.vlanId | Should -Be 104
        $vmotion.includeIpAddressRanges[0].endIpAddress | Should -Be '198.51.100.17'
    }
    It 'follows the uplink states of the port group' {
        $mgmt = $spec.networkSpecs | Where-Object networkType -EQ 'MANAGEMENT'
        $mgmt.activeUplinks | Should -Be @('uplink1')
        $mgmt.standbyUplinks | Should -Be @('uplink2')
    }
    It 'puts the overlay transport zone on the switch for NSX traffic' {
        $spec.dvsSpecs.dvsName | Should -Be @('test-vds01', 'test-vds02')
        $spec.dvsSpecs[0].PSObject.Properties.Name | Should -Not -Contain 'nsxtSwitchConfig'
        $spec.dvsSpecs[1].nsxtSwitchConfig.transportZones[0].name | Should -Be 'overlay-tz-mgmt-nsxt'
    }
    It 'writes the appliance sizes' {
        $spec.vcenterSpec.vmSize | Should -Be 'medium'
        $spec.vcenterSpec.storageSize | Should -Be 'lstorage'
        $spec.nsxtSpec.nsxtManagerSize | Should -Be 'large'
    }
    It 'expands the VCF Automation IP range' {
        $spec.vcfAutomationSpec.ipPool | Should -Be @('192.0.2.85', '192.0.2.86', '192.0.2.87', '192.0.2.88', '192.0.2.89')
    }
}

Describe 'Workbook choices' {
    It 'uses workflowType <Workflow> for <Option>' -TestCases @(
        @{ Option = 'Deploy a VCF Instance in an existing VCF fleet'; Workflow = 'VCF_EXTEND' }
        @{ Option = 'Deploy deferred components'; Workflow = 'VCF_COMPLETE' }
    ) {
        param($Option, $Workflow)
        $result = Invoke-SpecScript -Changes @{ 'VCF & VVF Planning' = @{ J19 = $Option } } -Parameters @{ Task = 'Installer' }
        (Read-Json $result.InstallerSpec).workflowType | Should -Be $Workflow
    }
    It 'leaves out the deferred components' {
        $result = Invoke-SpecScript -Changes @{ 'Deploy Management Domain' = @{ L47 = 'Selected' } } -Parameters @{ Task = 'Installer' }
        $names = (Read-Json $result.InstallerSpec).PSObject.Properties.Name
        foreach ($n in 'vcfOperationsSpec', 'vcfOperationsCollectorSpec', 'vcfAutomationSpec', 'licenseServerSpec') { $names | Should -Not -Contain $n }
    }
    It 'leaves out most passwords when they are auto-generated' {
        $result = Invoke-SpecScript -Changes @{ 'Deploy Management Domain' = @{ L81 = 'Selected' } } -Parameters @{ Task = 'Installer' }
        $spec = Read-Json $result.InstallerSpec
        $spec.nsxtSpec.PSObject.Properties.Name | Should -Not -Contain 'nsxtAdminPassword'
        $spec.vcenterSpec.rootVcenterPassword | Should -Be 'Fictional-Vc-01!'
    }
    It 'builds the stretch spec by default only when vSAN Stretched Cluster is Include' {
        (Invoke-SpecScript).StretchSpec | Should -BeNullOrEmpty
        (Invoke-SpecScript -Changes @{ 'Configure Management Domain' = @{ B17 = 'Include' } }).StretchSpec | Should -Exist
    }
    It 'rejects an unsupported deployment option' {
        { Invoke-SpecScript -Changes @{ 'VCF & VVF Planning' = @{ J19 = 'Something else' } } } | Should -Throw '*is not supported*'
    }
}

Describe 'Missing and wrong values' {
    It 'names the cell of a missing value in the JSON and the report' {
        $result = Invoke-SpecScript -Changes @{ 'Deploy Management Domain' = @{ L196 = '' } } -Parameters @{ Task = 'Installer' }
        $expected = "MISSING: vCenter FQDN ('Deploy Management Domain'!L196)"
        (Read-Json $result.InstallerSpec).vcenterSpec.vcenterHostname | Should -Be $expected
        Get-Content -LiteralPath $result.Report -Raw | Should -BeLike "*| vCenter FQDN | 'Deploy Management Domain'!L196 |*"
    }
    It 'fails on <Name>' -TestCases @(
        @{ Name = 'an IP range that is too small'; Cells = @{ L134 = '198.51.100.12' }; Text = '3 addresses for 4 hosts' }
        @{ Name = 'an IP range outside the subnet'; Cells = @{ L133 = '203.0.113.10'; L134 = '203.0.113.17' }; Text = 'outside 198.51.100.0/26' }
        @{ Name = 'a TEP range that ends outside the subnet'; Cells = @{ L156 = '198.51.100.200' }; Text = 'outside 198.51.100.128/26' }
        @{ Name = 'a vmnic that is used twice'; Cells = @{ L242 = 'vmnic0' }; Text = 'used twice: vmnic0' }
        @{ Name = 'a password that is too short'; Cells = @{ L313 = 'Short-01!' }; Text = 'length 9; must be at least 15' }
    ) {
        param($Name, $Cells, $Text)
        $result = Invoke-SpecScript -Changes @{ 'Deploy Management Domain' = $Cells } -Parameters @{ Task = 'Installer' }
        $result.Failed | Should -Be 1
        Get-Content -LiteralPath $result.Report -Raw | Should -BeLike "*$Text*"
    }
}

Describe 'vSAN Data-in-Transit rekey interval' {
    It 'writes <Minutes> minutes for mode <Mode>, default <Default>, custom <Custom>' -TestCases @(
        @{ Mode = 'Default'; Default = '6 Hours'; Custom = ''; Minutes = 360 }
        @{ Mode = 'Default'; Default = '12 hours'; Custom = ''; Minutes = 720 }
        @{ Mode = 'Default'; Default = '1 Day'; Custom = ''; Minutes = 1440 }
        @{ Mode = 'Default'; Default = '3 Days'; Custom = ''; Minutes = 4320 }
        @{ Mode = 'Default'; Default = '7 Days'; Custom = ''; Minutes = 10080 }
        @{ Mode = 'Custom'; Default = '12 hours'; Custom = '45'; Minutes = 45 }
    ) {
        param($Mode, $Default, $Custom, $Minutes)
        $result = Invoke-SpecScript -Changes @{ 'Deploy Management Domain' = @{ L60 = 'Selected'; L208 = $Mode; L209 = $Default; L210 = $Custom } } -Parameters @{ Task = 'Installer' }
        $result.Failed | Should -Be 0
        (Read-Json $result.InstallerSpec).datastoreSpec.vsanSpec.encryptionConfig.dataInTransitConfig.rekeyInterval | Should -Be $Minutes
    }
    It 'fails on a custom interval of <_> minutes' -ForEach '29', '10081', '2 hours' {
        $result = Invoke-SpecScript -Changes @{ 'Deploy Management Domain' = @{ L60 = 'Selected'; L208 = 'Custom'; L210 = $_ } } -Parameters @{ Task = 'Installer' }
        $result.Failed | Should -Be 1
    }
    It 'names the cell of a missing custom interval' {
        $result = Invoke-SpecScript -Changes @{ 'Deploy Management Domain' = @{ L60 = 'Selected'; L208 = 'Custom'; L210 = '' } } -Parameters @{ Task = 'Installer' }
        (Read-Json $result.InstallerSpec).datastoreSpec.vsanSpec.encryptionConfig.dataInTransitConfig.rekeyInterval | Should -BeLike "MISSING: *L210)"
    }
}

Describe 'Commissioning' {
    BeforeAll { $result = Invoke-SpecScript -Parameters @{ Task = 'Commission'; Commit = $true } }

    It 'writes the hosts as a JSON array' {
        $hosts = Read-Json $result.CommissionSpec
        @($hosts).Count | Should -Be 4
        $hosts[0].fqdn | Should -Be 'az2-esx01.example.com'
        $hosts[0].storageType | Should -Be 'VSAN_ESA'
        $hosts[0].networkPoolName | Should -Be 'test-az2-pool'
    }
    It 'writes the network pool' {
        $pool = Read-Json $result.NetworkPoolSpec
        $pool.networks.type | Should -Be @('VMOTION', 'VSAN')
        $pool.networks[1].ipPools[0].start | Should -Be '203.0.113.70'
    }
    It 'changes nothing with -Offline, not even with -Commit' {
        $result.PoolCreated | Should -BeFalse
        $result.HostsCommissioned | Should -BeFalse
    }
}

Describe 'Stretch spec' {
    BeforeAll {
        $result = Invoke-SpecScript -Parameters @{ Task = 'Stretch' }
        $spec = (Read-Json $result.StretchSpec).clusterUpdateSpec.clusterStretchSpec
    }

    It 'has the AZ2 hosts with their IDs from the workbook' {
        $spec.hostSpecs.hostName | Should -Be @(1..4 | ForEach-Object { "az2-esx0$_.example.com" })
        $spec.hostSpecs[3].id | Should -Be '00000000-0000-4000-8000-000000000004'
    }
    It 'keeps each host with its own ID when a host row is empty' {
        $gap = Invoke-SpecScript -Changes @{ 'Configure Management Domain' = @{ D364 = ''; D430 = '' } } -Parameters @{ Task = 'Stretch' }
        $hosts = (Read-Json $gap.StretchSpec).clusterUpdateSpec.clusterStretchSpec.hostSpecs
        $hosts.hostName | Should -Be @('az2-esx01.example.com', 'az2-esx03.example.com', 'az2-esx04.example.com')
        $hosts.id | Should -Be @(1, 3, 4 | ForEach-Object { "00000000-0000-4000-8000-00000000000$_" })
    }
    It 'separates the witness traffic, unless you choose otherwise' {
        $spec.witnessTrafficSharedWithVsanTraffic | Should -BeFalse
        $shared = Invoke-SpecScript -Parameters @{ Task = 'Stretch'; SharedWitnessTraffic = $true }
        (Read-Json $shared.StretchSpec).clusterUpdateSpec.clusterStretchSpec.witnessTrafficSharedWithVsanTraffic | Should -BeTrue
    }
    It 'has the witness and the AZ2 TEP pool' {
        $spec.witnessSpec.fqdn | Should -Be 'witness01.example.com'
        $spec.witnessSpec.vsanIp | Should -Be '203.0.113.200'
        $spec.networkSpec.nsxClusterSpec.ipAddressPoolsSpec[0].subnets[0].cidr | Should -Be '203.0.113.128/26'
        $spec.networkSpec.nsxClusterSpec.uplinkProfiles[0].transportVlan | Should -Be 206
    }
    It 'sets isEdgeClusterConfiguredForMultiAZ to <Expected> for <Choice>' -ForEach @(
        @{ Choice = 'Exclude'; Expected = $false }
        @{ Choice = 'Centralized Connectivity'; Expected = $true }
        @{ Choice = 'Distributed Connectivity'; Expected = $false }
    ) {
        $result = Invoke-SpecScript -Changes @{ 'Configure Management Domain' = @{ B13 = $Choice } } -Parameters @{ Task = 'Stretch' }
        (Read-Json $result.StretchSpec).clusterUpdateSpec.clusterStretchSpec.isEdgeClusterConfiguredForMultiAZ | Should -Be $Expected
    }
}

Describe 'Cell names and labels' {
    BeforeAll {
        function Get-AllJson($Result) { foreach ($file in $Result.InstallerSpec, $Result.CommissionSpec, $Result.NetworkPoolSpec, $Result.StretchSpec) { Get-Content -LiteralPath $file -Raw } }
        $all = @{ Task = 'All'; Stretch = 'Include' }
        $normal = Invoke-SpecScript -Parameters $all
    }

    It 'gives the same JSON when <Name>' -TestCases @(
        @{ Name = 'rows and columns moved'; Workbook = @{ MoveRows = 7; MoveColumns = 2 }; Report = $false }
        @{ Name = 'the cells have no names'; Workbook = @{ NoNames = $true }; Report = $true }
        @{ Name = 'the cells have no names and rows and columns moved'; Workbook = @{ NoNames = $true; MoveRows = 7; MoveColumns = 2 }; Report = $true }
    ) {
        param($Name, $Workbook, $Report)
        $result = Invoke-SpecScript -Parameters $all -Workbook $Workbook
        Get-AllJson $result | Should -Be (Get-AllJson $normal)
        (Get-Content -LiteralPath $result.Report -Raw) -like '*cell name(s) are not in this workbook*' | Should -Be $Report
    }
    It 'reports no missing names for the normal workbook' {
        Get-Content -LiteralPath $normal.Report -Raw | Should -Not -BeLike '*cell name(s) are not in this workbook*'
    }
    It 'does not report cells that are in the workbook as not found' {
        # The generated workbook is smaller than the real one, so some cells are really not there
        $line = "$((Get-Content -LiteralPath $normal.Report) -like '*Cells not found*')"
        $line | Should -BeLike '*input_region_ntp2_server*'
        foreach ($name in ($TestNames.Values -split '\r?\n' | ForEach-Object { $_.Split('|')[1] })) { $line | Should -Not -Match "\b$name\b" }
    }
    It 'reports an optional and a required cell without a name and label' {
        $changes = @{ 'Deploy Management Domain' = @{} }
        $drop = 'input_region_dns2_ip', 'input_mgmt_vc_fqdn'
        foreach ($line in ($TestNames['Deploy Management Domain'] -split '\r?\n')) { $ref, $name = $line.Split('|'); if ($name -in $drop) { $changes['Deploy Management Domain'][($ref -replace '^L', 'J')] = 'Another label' } }
        $changes['Deploy Management Domain'].Count | Should -Be 2
        $result = Invoke-SpecScript -Changes $changes -Parameters @{ Task = 'Installer' } -Workbook @{ NoNames = $true }
        $line = (Get-Content -LiteralPath $result.Report) -like '*Cells not found*'
        $line | Should -BeLike "*input_region_dns2_ip ('Deploy Management Domain' DNS / Server #2)*"
        $line | Should -BeLike '*input_mgmt_vc_fqdn*'
        (Read-Json $result.InstallerSpec).vcenterSpec.vcenterHostname | Should -BeLike 'MISSING*'
    }
    It 'gives the same deferred components when <Name>' -TestCases @(
        @{ Name = 'rows and columns moved'; Workbook = @{ MoveRows = 7; MoveColumns = 2 } }
        @{ Name = 'the cells have no names'; Workbook = @{ NoNames = $true } }
    ) {
        param($Name, $Workbook)
        $parameters = @{ Task = 'Installer'; DeploymentOption = 'DeferredComponents' }
        $expected = Get-Content -LiteralPath (Invoke-SpecScript -Parameters $parameters).InstallerSpec -Raw
        Get-Content -LiteralPath (Invoke-SpecScript -Parameters $parameters -Workbook $Workbook).InstallerSpec -Raw | Should -Be $expected
    }
    It 'follows the cell name when a label has another text' {
        $result = Invoke-SpecScript -Changes @{ 'Deploy Management Domain' = @{ J196 = 'Renamed label' } } -Parameters @{ Task = 'Installer' }
        (Read-Json $result.InstallerSpec).vcenterSpec.vcenterHostname | Should -Be 'vc01.example.com'
    }
    It 'does not read a <State> sheet' -TestCases @(@{ State = 'hidden' }, @{ State = 'veryHidden' }) {
        param($State)
        $parameters = @{ Task = 'Installer'; DeploymentOption = 'DeferredComponents' }
        $shown = Get-Content -LiteralPath (Invoke-SpecScript -Parameters $parameters).InstallerSpec -Raw
        $hidden = Get-Content -LiteralPath (Invoke-SpecScript -Parameters $parameters -Workbook @{ States = @{ 'Deploy Fleet Management Day-N' = $State } }).InstallerSpec -Raw
        $fqdn = ($TestRows['Deploy Fleet Management Day-N'] -split '\r?\n' | Where-Object { $_ -like '21|*' }).Split('|')[2]
        $shown | Should -BeLike "*$fqdn*"
        $hidden | Should -Not -BeLike "*$fqdn*"
        $hidden | Should -BeLike '*MISSING*'
    }
    It 'stops when the sheet with the management domain is hidden' {
        { Invoke-SpecScript -Workbook @{ States = @{ 'Deploy Management Domain' = 'hidden' } } } | Should -Throw "*no visible 'Deploy Management Domain' sheet*"
    }
    It 'names the moved cell of a missing value' {
        $result = Invoke-SpecScript -Changes @{ 'Deploy Management Domain' = @{ L196 = '' } } -Parameters @{ Task = 'Installer' } -Workbook @{ MoveRows = 7; MoveColumns = 2 }
        (Read-Json $result.InstallerSpec).vcenterSpec.vcenterHostname | Should -Be "MISSING: vCenter FQDN ('Deploy Management Domain'!N203)"
    }
}

Describe 'Output files' {
    It 'indents every JSON file with 4 spaces per level' {
        $installer = Invoke-SpecScript -Parameters @{ Task = 'Installer'; RedactPasswords = $true }
        $commission = Invoke-SpecScript -Parameters @{ Task = 'Commission' }
        $files = @($installer.InstallerSpec, ($installer.InstallerSpec -replace '\.json$', '.redacted.json'), $commission.CommissionSpec)
        foreach ($file in $files) {
            $level = 0
            foreach ($line in [IO.File]::ReadAllLines($file)) {
                if ($line -match '^\s*[}\]]') { $level-- }
                $line | Should -Match "^ {$(4 * $level)}\S"
                if ($line -match '[{\[]$') { $level++ }
            }
            $level | Should -Be 0
        }
    }
    It 'replaces every password in the redacted copy' {
        $result = Invoke-SpecScript -Parameters @{ Task = 'Installer'; RedactPasswords = $true }
        $redacted = Get-Content -LiteralPath ($result.InstallerSpec -replace '\.json$', '.redacted.json') -Raw
        $redacted | Should -Not -BeLike '*Fictional-*'
        $redacted | Should -BeLike '*<REDACTED>*'
        Get-Content -LiteralPath $result.Report -Raw | Should -Not -BeLike '*Fictional-*'
    }
    It 'writes to a run folder, or directly to the output folder with -Overwrite' {
        $run = Split-Path (Invoke-SpecScript).Report -Parent
        Split-Path $run -Leaf | Should -Match '^test-m01-\d{8}-\d{6}$'
        $fixed = Split-Path (Invoke-SpecScript -Parameters @{ Overwrite = $true }).Report -Parent
        Split-Path $fixed -Leaf | Should -Be 'out'
    }
}
