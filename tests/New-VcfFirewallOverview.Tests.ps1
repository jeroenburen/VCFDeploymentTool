#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Runs the script with the real port list on a small generated workbook. All data is fictional.

BeforeAll {
    . (Join-Path $PSScriptRoot 'TestWorkbook.ps1')
    $ScriptFile = Join-Path (Split-Path $PSScriptRoot -Parent) 'New-VcfFirewallOverview.ps1'

    # Cells of the workbook by name. The script does not look at the rows.
    $NameValues = @{
        mgmt_domain_deployment_type_chosen = 'VMware Cloud Foundation'; vcf_granular_option_chosen = 'Deploy a new VCF fleet'; input_mgmt_sddc_domain = 'test-m01'
        mgmt_domain_vcf_automation_later_chosen = 'Unselected'; mgmt_domain_ops_automation_later_chosen = 'Unselected'; mgmt_domain_vcf_operations_ha_mode_chosen = 'High Availability (Three-Node)'
        mgmt_stretched_cluster_result = 'Excluded'; wld_stretched_cluster_result = 'Excluded'; wld_domain_result = 'Excluded'; mgmt_principal_storage_chosen = 'vSAN-ESA'; wld_principal_storage_chosen = 'vSAN-ESA'
        cluster_result = 'Excluded'; mgmt_dual_stack_networking_chosen = 'Unselected'; mgmt_vns_result = 'Excluded'; wld_bgp_result = 'Excluded'; mgmt_avi_loadbalancer_result = 'Excluded'; wld_avi_loadbalancer_result = 'Excluded'
        mgmt_supervisor_result = 'Excluded'; wld_iaas_result = 'Excluded'; mgmt_hcx_result = 'Excluded'; wld_hcx_result = 'Excluded'
        mgmt_nsxt_federation_result = 'Excluded'; wld_nsxt_federation_result = 'Excluded'; flt_logs_result = 'Excluded'; flt_net_result = 'Excluded'
        flt_vidb_identity_provider_chosen = 'AD/LDAP'; flt_vidb_result = 'Excluded'; flt_vidb_vip_ip = 'Value Missing'; input_flt_vidb_vip_ip = ''; input_flt_vidb_vip_fqdn = ''
        input_flt_fc_ip = '192.0.2.40'; input_vcf_installer_ip = '192.0.2.9'; input_sddc_mgr_ip = '192.0.2.10'; input_mgmt_vc_ip = '192.0.2.11'
        input_mgmt_nsxt_vip_ip = '192.0.2.20'; input_mgmt_nsxt_mgra_ip = '192.0.2.21'; input_mgmt_nsxt_mgrb_ip = '192.0.2.22'; input_mgmt_nsxt_mgrc_ip = '192.0.2.23'
        input_region_dns1_ip = '192.0.2.4'; input_region_dns2_ip = ''; input_region_ntp1_server = 'ntp1.example.com'; input_region_ntp2_server = ''
        input_xreg_vrops_virtual_ip = '192.0.2.30'; input_xreg_vrops_nodea_ip = '192.0.2.31'; input_xreg_vrops_nodeb_ip = '192.0.2.32'; input_xreg_vrops_nodec_ip = '192.0.2.33'; input_xreg_vrops_collector_ip = '192.0.2.34'
        input_flt_lc_ip = ''; input_flt_lc_fqdn = 'license01.example.com'; input_xreg_vra_virtual_ip = '192.0.2.35'; input_flt_auto_node_pool_start_ip = '192.0.2.85'; input_flt_auto_node_pool_end_ip = '192.0.2.89'
        input_flt_vcfms_node_pool_start_ip = '192.0.2.70'; input_flt_vcfms_node_pool_end_ip = '192.0.2.84'; input_mgmt_witness_ip = ''; input_mgmt_witness_fqdn = ''
        input_mgmt_az1_host1_mgmt_ip = '192.0.2.101'; input_mgmt_az1_host2_mgmt_ip = '192.0.2.102'; input_mgmt_az1_host3_mgmt_ip = ''; input_mgmt_az1_host4_mgmt_ip = ''; input_mgmt_az1_mgmt_gateway_cidr = '192.0.2.97/27'
        input_mgmt_az1_vmotion_pool_start_ip = '198.51.100.10'; input_mgmt_az1_vmotion_pool_end_ip = '198.51.100.17'; input_mgmt_az1_vmotion_gateway_cidr = '198.51.100.1/26'
        input_mgmt_az1_vsan_pool_start_ip = ''; input_mgmt_az1_vsan_pool_end_ip = ''; input_mgmt_az1_vsan_gateway_cidr = '198.51.100.65/26'
        input_sftp_server = '192.0.2.200'; input_sftp_server_port = ''
        input_wld_vc_ip = '203.0.113.71'; input_wld_az1_host1_mgmt_ip = ''; input_wld_az1_mgmt_gateway_cidr = '203.0.113.1/26'
    }

    function Invoke-Overview {
        # Builds a workbook with changed named values, and returns the result of the script.
        # -HiddenNames are cells on a hidden sheet, named as in the real workbook. -Without leaves names out of the visible sheet.
        param([hashtable]$Names = @{}, [hashtable]$HiddenNames = @{}, [string[]]$Without = @(), [string]$HiddenState = 'hidden', [hashtable]$Parameters = @{}, [string]$RuntimeIp)
        $folder = Join-Path $TestDrive ([guid]::NewGuid().ToString())
        $sheets = [ordered]@{ 'Values & names' = @{}; 'Hidden sheet' = @{} }
        if ($RuntimeIp) { $sheets['Deploy Management Domain'] = @{ P90 = $RuntimeIp; Q90 = 'VCF services runtime for VCF Automation' } }
        $all = $NameValues.Clone(); foreach ($key in $Names.Keys) { $all[$key] = $Names[$key] }
        foreach ($key in @($Without) + @($HiddenNames.Keys)) { $all.Remove($key) }
        $defined = @{}; $row = 0
        foreach ($key in $all.Keys) { $row++; $sheets['Values & names']["C$row"] = $all[$key]; $defined[$key] = "'Values & names'!`$C`$$row" }
        foreach ($key in $HiddenNames.Keys) { $row++; $sheets['Hidden sheet']["C$row"] = $HiddenNames[$key]; $defined[$key] = "'Hidden sheet'!`$C`$$row" }
        [void](New-Item -ItemType Directory -Path $folder)
        Write-TestWorkbook -Path (Join-Path $folder 'workbook.xlsx') -Sheets $sheets -Names $defined -States @{ 'Hidden sheet' = $HiddenState }
        # Custom rules of the person who runs the tests must not change the results
        if (-not $Parameters.ContainsKey('CustomRulesPath')) { $Parameters = $Parameters + @{ CustomRulesPath = '' } }
        & $ScriptFile -WorkbookPath (Join-Path $folder 'workbook.xlsx') -OutputFolder (Join-Path $folder 'out') @Parameters 6>$null
    }
    function Find-Rule($Result, [string]$Source, [string]$Destination, [string]$Port, [string]$Domain = '*') {
        $Result.Rules | Where-Object { $_.Source -like $Source -and $_.Destination -like $Destination -and ($_.Port -split ', ') -contains $Port -and $_.Domain -like $Domain }
    }
    function Read-Entry([string]$Path, [string]$Entry) {
        $zip = [System.IO.Compression.ZipFile]::OpenRead($Path)
        try { $reader = New-Object System.IO.StreamReader($zip.GetEntry($Entry).Open()); $reader.ReadToEnd(); $reader.Dispose() } finally { $zip.Dispose() }
    }
}

Describe 'Cells without a name' {
    It 'finds the address of the VCF Automation services runtime by its note' {
        $result = Invoke-Overview -RuntimeIp '192.0.2.36'
        ($result.Endpoints | Where-Object { $_.Address -like '*192.0.2.36*' }) | Should -Not -BeNullOrEmpty
    }
}

Describe 'Hidden sheets' {
    It 'does not read a <State> sheet' -TestCases @(@{ State = 'hidden' }, @{ State = 'veryHidden' }) {
        param($State)
        $result = Invoke-Overview -HiddenNames @{ input_mgmt_vc_ip = '192.0.2.99' } -HiddenState $State
        $result.Endpoints.Address -join ' ' | Should -Not -BeLike '*192.0.2.99*'
        $endpoint = $result.Endpoints | Where-Object Name -EQ 'vCenter Server'
        $endpoint.Address | Should -Be 'MISSING: mgmt vc'
        $endpoint.Where | Should -Be 'cell name input_mgmt_vc_ip, not on a visible sheet'
    }
    It 'reads the same sheet when it is visible' {
        $result = Invoke-Overview -HiddenNames @{ input_mgmt_vc_ip = '192.0.2.99' } -HiddenState 'visible'
        ($result.Endpoints | Where-Object Name -EQ 'vCenter Server').Address | Should -Be '192.0.2.99'
    }
    It 'names the products that the visible sheets do not mention' {
        $result = Invoke-Overview
        $result.Products.products_vdefend.Known | Should -BeFalse
        $result.Rules.Product | Should -Not -Contain 'vDefend'
        $warning = $result.Warnings | Where-Object { $_ -like 'The visible sheets do not say*' }
        foreach ($key in 'products_vdefend', 'products_live_recovery', 'products_dsm', 'products_private_ai') { $warning | Should -BeLike "*$key*" }
        ([xml](Read-Entry $result.File 'xl/worksheets/sheet1.xml')).DocumentElement.InnerText | Should -BeLike '*products_vdefendUnknown*'
    }
    It 'does not name a product that -IncludeProduct or -ExcludeProduct settles' {
        $result = Invoke-Overview -Parameters @{ IncludeProduct = 'products_dsm'; ExcludeProduct = 'products_vdefend' }
        $warning = $result.Warnings | Where-Object { $_ -like 'The visible sheets do not say*' }
        $warning | Should -Not -Match 'products_dsm|products_vdefend'
        $result.Products.products_dsm.Mgmt | Should -BeTrue
    }
    It 'reports input cells that are not found, also optional ones' {
        $result = Invoke-Overview -Without 'input_region_dns2_ip', 'input_mgmt_az1_host4_mgmt_ip'
        $warning = $result.Warnings | Where-Object { $_ -like '*input cell(s) are not on a visible sheet*' }
        $warning | Should -BeLike '*input_mgmt_az1_host4_mgmt_ip*input_region_dns2_ip*'
        ($result.Endpoints | Where-Object Name -EQ 'ESX').Address | Should -Be "192.0.2.101`n192.0.2.102"
    }
    It 'does not report input cells that are only empty' {
        $warning = (Invoke-Overview).Warnings | Where-Object { $_ -like '*input cell(s) are not on a visible sheet*' }
        $warning | Should -Not -Match 'input_region_dns2_ip|input_mgmt_vc'
    }
    It 'uses the host names of the second availability zone when the IP addresses are empty' {
        $result = Invoke-Overview -Names @{ mgmt_stretched_cluster_result = 'Included'; input_mgmt_az2_host1_mgmt_ip = ''; input_mgmt_az2_host1_fqdn = 'esx11.example.com' }
        ($result.Endpoints | Where-Object Name -EQ 'ESX').Address | Should -BeLike '*esx11.example.com*'
    }
    It 'reports a choice that is only on a hidden sheet' {
        $result = Invoke-Overview -HiddenNames @{ flt_logs_result = 'Included' }
        $result.Products.products_vcf_ops_logs.Known | Should -BeFalse
        $result.Warnings | Where-Object { $_ -like 'Choices that are not on a visible sheet*flt_logs_result*' } | Should -Not -BeNullOrEmpty
        (Invoke-Overview).Warnings | Should -Not -Match 'Choices that are not on a visible sheet'
    }
}

Describe 'A single management domain' {
    BeforeAll { $result = Invoke-Overview }

    It 'has the addresses of both sides' {
        $rule = Find-Rule $result 'ESX' 'vCenter Server' '443'
        $rule.Status | Should -Be 'Required'
        $rule.SourceAddress | Should -Be "192.0.2.101`n192.0.2.102"
        $rule.DestinationAddress | Should -Be '192.0.2.11'
        $rule.Addresses | Should -Be 'Complete'
    }
    It 'writes a pool as a range and uses the subnet when the pool is empty' {
        $pools = Invoke-Overview -Names @{ mgmt_stretched_cluster_result = 'Included' }
        (Find-Rule $pools 'ESX vMotion' 'ESX vMotion' '8000').SourceAddress | Should -BeLike '198.51.100.10-198.51.100.17*'
        ((Find-Rule $pools 'ESX vSAN' 'ESX vSAN' '2233').SourceAddress -split "`n")[0] | Should -Be '198.51.100.64/26'
    }
    It 'uses the FQDN when there is no IP address' {
        ($result.Endpoints | Where-Object Name -EQ 'License Server').Address | Should -Be 'license01.example.com'
    }
    It 'lists a flow once, although several products publish it' {
        $keys = foreach ($r in $result.Rules) { foreach ($protocol in ($r.Protocol -split ', ')) { foreach ($port in ($r.Port -split ', ')) { $r.Domain, $r.SourceId, $r.DestinationId, $protocol, $port -join '|' } } }
        @($keys | Group-Object | Where-Object Count -GT 1).Count | Should -Be 0
    }
    It 'asks for a decision when the workbook does not know' {
        $rule = Find-Rule $result 'DHCPv4 Server' 'vCenter Server' '68'
        $rule.Status | Should -Be 'Decide'
        $rule.Condition | Should -Be 'DHCPv4 is used'
        $rule.SourceAddress | Should -Be 'TO FILL IN: DHCPv4 Server'
        $rule.Addresses | Should -Be 'Fill in'
    }
    It 'marks the assumed Fleet Manager address' {
        $rule = Find-Rule $result 'SDDC Manager' '*Fleet Manager' '443'
        $rule.Status | Should -Be 'Check'
        $rule.DestinationAddress | Should -Be '192.0.2.40'
        $rule.Remarks | Should -BeLike '*confirm it*'
    }
    It 'marks rules that are for the deployment only' {
        $rules = @($result.Rules | Where-Object { $_.Source -eq 'VCF Installer' -and $_.Status -eq 'Required' })
        $rules.Count | Should -BeGreaterThan 0
        $rules.Period | Select-Object -Unique | Should -Be 'Deployment only'
    }
    It 'has nothing for the workload domain or for products that are not deployed' {
        $result.Rules.Domain | Should -Not -Contain 'Wld'
        $result.Rules.Product | Should -Not -Contain 'VCF Operations HCX'
        $result.Products.products_vks.Mgmt | Should -BeFalse
    }
    It 'includes VCF Automation when it is deployed at bring-up' {
        $result.Products.products_vcf_automation.Mgmt | Should -BeTrue
        ($result.Endpoints | Where-Object Name -EQ 'VCF Automation').Address | Should -BeLike "192.0.2.35*192.0.2.85-192.0.2.89*"
    }
}

Describe 'Rules within one subnet' {
    It 'leaves out a rule with all addresses in one subnet, and says how many' {
        $result = Invoke-Overview
        Find-Rule $result 'ESX' 'ESX' '902' | Should -BeNullOrEmpty
        Find-Rule $result 'ESX vMotion' 'ESX vMotion' '8000' | Should -BeNullOrEmpty
        $result.SameSubnet | Should -BeGreaterThan 0
        ([xml](Read-Entry $result.File 'xl/worksheets/sheet1.xml')).DocumentElement.InnerText | Should -BeLike "*same subnet$($result.SameSubnet)Combinations*"
    }
    It 'lists them with -IncludeSameSubnet' {
        $result = Invoke-Overview -Parameters @{ IncludeSameSubnet = $true }
        Find-Rule $result 'ESX vMotion' 'ESX vMotion' '8000' | Should -Not -BeNullOrEmpty
        $result.SameSubnet | Should -Be 0
    }
    It 'leaves out rules between components in one subnet' {
        $result = Invoke-Overview -Names @{ input_mgmt_az1_mgmt_vm_gateway_cidr = '192.0.2.1/27' }
        Find-Rule $result 'SDDC Manager' 'vCenter Server' '443' | Should -BeNullOrEmpty
        Find-Rule $result 'ESX' 'vCenter Server' '443' | Should -Not -BeNullOrEmpty
        Find-Rule (Invoke-Overview) 'SDDC Manager' 'vCenter Server' '443' | Should -Not -BeNullOrEmpty -Because 'the subnet is not known'
    }
    It 'keeps a rule when <Why>' -TestCases @(
        @{ Why = 'a host is in another subnet'; Names = @{ input_mgmt_az1_host3_mgmt_ip = '192.0.2.130' } }
        @{ Why = 'an address is a host name'; Names = @{ input_mgmt_az1_host3_mgmt_ip = 'esx03.example.com' } }
        @{ Why = 'the subnet is not filled in'; Names = @{ input_mgmt_az1_mgmt_gateway_cidr = '' } }
        @{ Why = 'the cluster is stretched'; Names = @{ mgmt_stretched_cluster_result = 'Included'; input_mgmt_az2_host1_mgmt_ip = '203.0.113.101'; input_mgmt_az2_mgmt_cidr = '203.0.113.96/27' } }
        @{ Why = 'the address of the second zone is missing'; Names = @{ mgmt_stretched_cluster_result = 'Included' } }
    ) {
        param($Why, $Names)
        Find-Rule (Invoke-Overview -Names $Names) 'ESX' 'ESX' '902' | Should -Not -BeNullOrEmpty
    }
}

Describe 'SFTP backup' {
    It 'has a rule for every component that makes a backup' {
        $result = Invoke-Overview -Names @{ wld_domain_result = 'Included'; input_wld_nsxt_vip_ip = '203.0.113.80' }
        foreach ($source in 'SDDC Manager', 'NSX Manager', 'VCF Management Services Platform', 'VCF Automation') {
            $rules = @(Find-Rule $result $source 'SFTP backup server' '22')
            $rules.Count | Should -Be $(if ($source -eq 'NSX Manager') { 2 } else { 1 }) -Because $source
            $rules.Status | Select-Object -Unique | Should -Be 'Required'
            $rules.DestinationAddress | Select-Object -Unique | Should -Be '192.0.2.200'
        }
        $vcenter = Find-Rule $result 'vCenter Server' 'SFTP backup server' '22' 'Mgmt'
        $vcenter.DestinationAddress | Should -Be '192.0.2.200'
        $vcenter.Status | Should -Be 'Decide'
    }
    It 'uses the port of the workbook and asks for a missing server' {
        $result = Invoke-Overview -Names @{ input_sftp_server = ''; input_sftp_server_port = '2222' }
        (Find-Rule $result 'SDDC Manager' 'SFTP backup server' '2222').DestinationAddress | Should -Be 'MISSING: sftp server'
        Find-Rule $result '*' 'SFTP backup server' '22' | Should -BeNullOrEmpty
    }
}

Describe 'The vSAN witness' {
    BeforeAll { $result = Invoke-Overview -Names @{ mgmt_stretched_cluster_result = 'Included'; input_mgmt_witness_ip = '203.0.113.200'; input_mgmt_witness_dns1_ip = '203.0.113.4' } }
    It 'has the witness traffic in both directions, from the management addresses of the hosts' {
        foreach ($port in '2233', '12321', '12345', '23451') {
            $to = Find-Rule $result 'ESX' 'vSAN Witness' $port; $from = Find-Rule $result 'vSAN Witness' 'ESX' $port
            $to.Status | Should -Be 'Required'; $from.Status | Should -Be 'Required'
            $to.SourceAddress | Should -BeLike '192.0.2.101*'; $from.DestinationAddress | Should -Be $to.SourceAddress
            $to.DestinationAddress | Should -Be '203.0.113.200'
        }
        Find-Rule $result 'ESX' 'vSAN Witness' 'type 8 code 0' | Should -Not -BeNullOrEmpty
    }
    It 'has no witness traffic on the vSAN addresses' {
        $result.Rules | Where-Object { 'vSAN Witness' -in $_.Source, $_.Destination -and 'ESX vSAN' -in $_.Source, $_.Destination } | Should -BeNullOrEmpty
        Find-Rule $result 'ESX vSAN' 'ESX vSAN' '2233' | Should -Not -BeNullOrEmpty
    }
    It 'uses the vSAN addresses when the witness traffic is shared' {
        $names = @{ mgmt_stretched_cluster_result = 'Included'; input_mgmt_witness_ip = '203.0.113.200' }
        $shared = Invoke-Overview -Names $names -Parameters @{ SharedWitnessTraffic = $true }
        foreach ($port in '2233', '12321', '12345', '23451', '12443') {
            Find-Rule $shared 'ESX vSAN' 'vSAN Witness' $port | Should -Not -BeNullOrEmpty
            Find-Rule $shared 'vSAN Witness' 'ESX vSAN' $port | Should -Not -BeNullOrEmpty
        }
        $shared.Rules | Where-Object { 'vSAN Witness' -in $_.Source, $_.Destination -and 'ESX' -in $_.Source, $_.Destination } | Should -BeNullOrEmpty
        Find-Rule $shared 'SDDC Manager' 'vSAN Witness' '443' | Should -Not -BeNullOrEmpty
        @($shared.Warnings -like 'Witness traffic is shared*').Count | Should -Be 1
        @($result.Warnings -like 'Witness traffic separation is assumed*').Count | Should -Be 1
    }
    It 'asks for a check of the port that the sources do not agree on' {
        (Find-Rule $result 'ESX' 'vSAN Witness' '12443').Status | Should -Be 'Check'
    }
    It 'has the management traffic of vCenter and SDDC Manager' {
        foreach ($source in 'vCenter Server', 'SDDC Manager') {
            (Find-Rule $result $source 'vSAN Witness' '443').Protocol | Should -Be 'TCP'
            $rule = Find-Rule $result $source 'vSAN Witness' '902'
            $rule.Status | Should -Be 'Required'; $rule.Protocol | Should -Be 'TCP, UDP'
        }
    }
    It 'has the ESX management rules' {
        (Find-Rule $result 'vCenter Server' 'vSAN Witness' '443').Status | Should -Be 'Required'
        (Find-Rule $result 'vSAN Witness' 'vCenter Server' '902').SourceAddress | Should -Be '203.0.113.200'
        (Find-Rule $result 'vSAN Witness' 'NTP Server*' '123').DestinationAddress | Should -Be 'ntp1.example.com'
        (Find-Rule $result 'Management Workstations' 'vSAN Witness' '22').Condition | Should -Be 'SSH access is enabled'
        (Find-Rule $result 'vSAN Witness' 'DNS*' '53').DestinationAddress | Should -Be '203.0.113.4'
        (Find-Rule $result 'ESX' 'DNS*' '53').DestinationAddress | Should -Be '192.0.2.4'
    }
    It 'does not get the rules for hosts of the cluster' {
        Find-Rule $result 'SDDC Manager' 'vSAN Witness' '22' | Should -BeNullOrEmpty
        Find-Rule $result 'ESX' 'vSAN Witness' '902' | Should -BeNullOrEmpty
    }
    It 'is named in the warnings, only when there is one' {
        @($result.Warnings -like 'The vSAN witness is an ESX host*').Count | Should -Be 1
        $other = Invoke-Overview
        @($other.Warnings -like 'The vSAN witness*').Count | Should -Be 0
        $other.Rules.Source + $other.Rules.Destination | Should -Not -Contain 'vSAN Witness'
    }
}

Describe 'Workbook choices' {
    It 'reports a missing address with the cell to fill in' {
        $result = Invoke-Overview -Names @{ input_mgmt_vc_ip = '' }
        $endpoint = $result.Endpoints | Where-Object Name -EQ 'vCenter Server'
        $endpoint.Address | Should -Be 'MISSING: mgmt vc'
        $endpoint.Where | Should -Match "^'Values & names'!C\d+$"
        $result.Warnings | Should -Contain "$(@($result.Endpoints | Where-Object Address -Like '*MISSING:*').Count) endpoint(s) miss an address that belongs in the workbook. See MISSING on the Endpoints sheet."
    }
    It 'does not ask for the extra nodes of a single-node deployment' {
        $nodes = @{ input_mgmt_nsxt_mgrb_ip = ''; input_mgmt_nsxt_mgrc_ip = '' }
        ((Invoke-Overview -Names $nodes).Endpoints | Where-Object Name -EQ 'NSX Manager').Complete | Should -BeFalse
        ((Invoke-Overview -Names ($nodes + @{ mgmt_domain_vcf_operations_ha_mode_chosen = 'Simple (Single-Node)' })).Endpoints | Where-Object Name -EQ 'NSX Manager').Complete | Should -BeTrue
    }
    It 'writes consecutive hosts as a range' {
        $result = Invoke-Overview -Names @{ input_mgmt_az1_host3_mgmt_ip = '192.0.2.103'; input_mgmt_az1_host4_mgmt_ip = '192.0.2.110' }
        ($result.Endpoints | Where-Object Name -EQ 'ESX').Address | Should -Be "192.0.2.101-192.0.2.103`n192.0.2.110"
    }
    It 'keeps the domains apart' {
        $result = Invoke-Overview -Names @{ wld_domain_result = 'Included'; wld_principal_storage_chosen = 'NFSv3' }
        (Find-Rule $result 'ESX' 'vCenter Server' '443' 'Mgmt').DestinationAddress | Should -Be '192.0.2.11'
        $wld = Find-Rule $result 'ESX' 'vCenter Server' '443' 'Wld'
        $wld.DestinationAddress | Should -Be '203.0.113.71'
        $wld.SourceAddress | Should -Be '203.0.113.0/26'
        Find-Rule $result 'ESX vSAN' 'ESX vSAN' '2233' 'Wld' | Should -BeNullOrEmpty
    }
    It 'adds the second availability zone and the witness for a stretched cluster' {
        $names = @{ mgmt_stretched_cluster_result = 'Included'; input_mgmt_az2_host1_mgmt_ip = '203.0.113.101'; input_mgmt_az2_host2_mgmt_ip = '203.0.113.102'
            input_mgmt_az2_vmotion_network = '203.0.113.128'; input_mgmt_az2_vmotion_mask = '255.255.255.192' }
        $result = Invoke-Overview -Names $names
        (Find-Rule $result 'ESX' 'vCenter Server' '443').SourceAddress | Should -Be "192.0.2.101`n192.0.2.102`n203.0.113.101`n203.0.113.102"
        (Find-Rule $result 'ESX vMotion' 'ESX vMotion' '8000').SourceAddress | Should -Be "198.51.100.10-198.51.100.17`n203.0.113.128/26"
        (Find-Rule $result 'vSAN Witness' 'ESX' '2233').SourceAddress | Should -Be 'MISSING: mgmt witness'
    }
    It 'treats Active Directory as <Status> when authentication is <Result>' -TestCases @(
        @{ Result = 'Included'; Provider = 'AD/LDAP'; Status = 'Required' }
        @{ Result = 'Excluded'; Provider = 'AD/LDAP'; Status = 'Decide' }
        @{ Result = 'Included'; Provider = 'Open LDAP'; Status = $null }
    ) {
        param($Result, $Provider, $Status)
        $overview = Invoke-Overview -Names @{ input_flt_vidb_vip_ip = '192.0.2.41'; flt_vidb_result = $Result; flt_vidb_identity_provider_chosen = $Provider }
        (Find-Rule $overview 'VCF Identity Broker' 'Microsoft Active Directory*' '3269').Status | Should -Be $Status
    }
    It 'follows -IncludeProduct and -ExcludeProduct' {
        $result = Invoke-Overview -Parameters @{ IncludeProduct = 'products_live_recovery'; ExcludeProduct = 'products_vcf_operations' }
        (Find-Rule $result '*Proxy appliance' '*' '433').Remarks | Should -BeLike '*possibly a typo for 443*'
        $result.Rules.Product | Should -Not -Contain 'VCF Operations'
        { Invoke-Overview -Parameters @{ IncludeProduct = 'products_other' } } | Should -Throw "Unknown product*"
    }
    It 'stops when the workbook has no calculated values' {
        { Invoke-Overview -Names @{ mgmt_stretched_cluster_result = '' } } | Should -Throw '*has no calculated values*'
        { Invoke-Overview -Without 'mgmt_stretched_cluster_result' } | Should -Throw '*mgmt_stretched_cluster_result*'
    }
}

Describe 'Own rules and corrections' {
    BeforeAll {
        function Invoke-Custom([string]$Json) {
            $path = Join-Path $TestDrive "$([guid]::NewGuid()).json"
            [IO.File]::WriteAllText($path, $Json)
            Invoke-Overview -Parameters @{ CustomRulesPath = $path }
        }
    }
    It 'adds rules and addresses' {
        $result = Invoke-Custom '{"endpoints": {"Monitoring": {"address": ["192.0.2.200", "192.0.2.201"]}, "DHCPv4 Server": {"address": "192.0.2.202"}},
            "rules": [{"source": "Monitoring", "destination": "vCenter Server", "ports": [8443], "protocols": ["TCP"], "purpose": "Health"},
                      {"source": "Monitoring", "destination": "SDDC Manager Management IP address", "ports": ["8443"], "protocols": ["TCP"], "condition": {"allProducts": ["products_hcx"]}}]}'
        $rule = Find-Rule $result 'Monitoring' 'vCenter Server' '8443'
        $rule.Status | Should -Be 'Required'
        $rule.SourceAddress | Should -Be "192.0.2.200`n192.0.2.201"
        $rule.DestinationAddress | Should -Be '192.0.2.11'
        $rule.Product | Should -Be 'Own rule'
        Find-Rule $result 'Monitoring' 'SDDC Manager' '8443' | Should -BeNullOrEmpty
        (Find-Rule $result 'DHCPv4 Server' 'vCenter Server' '68').SourceAddress | Should -Be '192.0.2.202'
    }
    It 'changes and leaves out rules of the port list' {
        $ids = '6a1656039044725e5fb7c30b', '6a1656049044725e5fb7c318'   # NSX Manager cluster, 443 and 9000
        $before = Invoke-Overview
        $before.Rules.RuleIds -split "`n" | Should -Contain $ids[1]
        $result = Invoke-Custom ('{"corrections": [{"id": "' + $ids[0] + '", "ports": ["8443"], "reason": "Test"}, {"id": "' + $ids[1] + '", "exclude": true}, {"id": "gone", "exclude": true}]}')
        (Find-Rule $result 'NSX Manager' 'NSX Manager' '8443').RuleIds -split "`n" | Should -Contain $ids[0]
        $result.Rules.RuleIds -split "`n" | Should -Not -Contain $ids[1]
        $result.Warnings | Should -Contain 'The correction for rule gone is not used, because the port list has no rule with that id.'
    }
    It 'stops at a mistake: <Message>' -TestCases @(
        @{ Message = "*unknown field 'port'*"; Json = '{"rules": [{"source": "ESX", "destination": "ESX", "port": "1", "protocols": ["TCP"]}]}' }
        @{ Message = '*has no protocols*'; Json = '{"rules": [{"source": "NSX Manager", "destination": "NSX Manager", "ports": ["1"]}]}' }
        @{ Message = "*Endpoint 'Nowhere'*"; Json = '{"rules": [{"source": "Nowhere", "destination": "NSX Manager", "ports": ["1"], "protocols": ["TCP"]}]}' }
        @{ Message = "*Unknown product 'products_x'*"; Json = '{"rules": [{"source": "NSX Manager", "destination": "NSX Manager", "ports": ["1"], "protocols": ["TCP"], "condition": {"allProducts": ["products_x"]}}]}' }
    ) {
        param($Message, $Json)
        { Invoke-Custom $Json } | Should -Throw $Message
    }
    It 'accepts the example' {
        $result = Invoke-Overview -Parameters @{ CustomRulesPath = Join-Path (Split-Path $PSScriptRoot -Parent) 'firewall/custom-firewall-rules.example.json' }
        $result.Warnings | Should -Not -Match 'correction'
        $result.Rules.Product | Should -Contain 'Own rule'
    }
}

Describe 'BGP of the NSX Edge nodes' {
    It 'has the uplinks and the switches, without prefix length and with the second zone' {
        $names = @{ mgmt_vns_result = 'Included'; mgmt_stretched_cluster_result = 'Included'; input_mgmt_az1_tor1_peer_ip = '198.51.100.129'; input_mgmt_az1_tor2_peer_ip = '198.51.100.137'; input_mgmt_az2_tor1_peer_ip = '198.51.100.145'; input_mgmt_az2_tor2_peer_ip = '' }
        foreach ($x in @('en1_uplink01', 130), @('en1_uplink02', 138), @('en2_uplink01', 131), @('en2_uplink02', 139)) { $names["input_mgmt_az1_$($x[0])_interface_cidr"] = "198.51.100.$($x[1])/29" }
        $result = Invoke-Overview -Names $names
        $rule = Find-Rule $result 'NSX Edge BGP uplinks' 'Top of Rack switches*' '179'
        $rule.Status | Should -Be 'Required'
        $rule.SourceAddress | Should -Be "198.51.100.130`n198.51.100.138`n198.51.100.131`n198.51.100.139"
        $rule.DestinationAddress | Should -Be "198.51.100.129`n198.51.100.137`n198.51.100.145`nMISSING: mgmt az2 tor2 peer"
        Find-Rule $result 'Top of Rack switches*' 'NSX Edge BGP uplinks' '179' | Should -Not -BeNullOrEmpty
        (Find-Rule $result 'NSX Edge BGP uplinks' 'Top of Rack switches*' '3784').Condition | Should -Be 'BFD is used for BGP'
        $result.Warnings | Should -Not -Match 'peer_fqdn'
    }
    It 'is not there without Edge nodes' { Find-Rule (Invoke-Overview) '*' '*' '179' | Should -BeNullOrEmpty }
}

Describe 'Micro-segmentation with NSX' {
    BeforeAll {
        # The design with an overlay segment: VCF Operations and VCF Automation come after bring-up, in their own subnet
        $fleet = @{
            mgmt_domain_ops_automation_later_chosen = 'Selected'; mgmt_vns_result = 'Included'; flt_logs_result = 'Included'; input_region_ntp1_server = '192.0.2.5'
            input_mgmt_az1_mgmt_vm_gateway_cidr = '192.0.2.1/27'; input_flt_vidb_vip_ip = '192.0.2.91'; input_flt_logs_vip_ip = '192.0.2.92'; input_flt_ic_ip = '192.0.2.93'; input_flt_sr_ip = '192.0.2.94'
            input_flt_def_vcf_operations_virtual_ip = '203.0.113.130'; input_flt_def_vcf_operations_nodea_ip = '203.0.113.131'; input_flt_def_vcf_operations_nodeb_ip = '203.0.113.132'; input_flt_def_vcf_operations_nodec_ip = '203.0.113.133'
            input_flt_def_vcf_operations_lc_ip = '203.0.113.134'; input_flt_def_vcf_operations_proxy_ip = '192.0.2.25'; input_flt_def_vcf_operations_az1_vcf_mgmt_gateway_cidr = '203.0.113.129/26'
        }
        function Invoke-Nsx([hashtable]$Parameters = @{}, [hashtable]$Names = @{}) { $all = $fleet.Clone(); foreach ($k in $Names.Keys) { $all[$k] = $Names[$k] }; if (-not $Parameters.NsxPolicy) { $Parameters = $Parameters + @{ NsxPolicy = 'Monitor' } }; Invoke-Overview -Names $all -Parameters $Parameters }
        function Read-Nsx([string]$Path) {
            # The objects of the JSON, by id
            $json = Get-Content $Path -Raw | ConvertFrom-Json
            $found = @{ Service = @{}; Group = @{}; Policy = @{}; Rule = @{} }
            foreach ($c in $json.children) {
                if ($c.resource_type -eq 'ChildService') { $found.Service["/infra/services/$($c.Service.id)"] = $c.Service; continue }
                foreach ($x in $c.children) {
                    if ($x.resource_type -eq 'ChildGroup') { $found.Group["/infra/domains/default/groups/$($x.Group.id)"] = $x.Group; continue }
                    $found.Policy[$x.SecurityPolicy.id] = $x.SecurityPolicy
                    foreach ($rule in $x.SecurityPolicy.children.Rule) { $found.Rule.ContainsKey($rule.id) | Should -BeFalse; $found.Rule[$rule.id] = $rule }
                }
            }
            return $found
        }
        $nsx = Invoke-Nsx
        $core = Read-Nsx $nsx.NsxFiles[0]; $second = Read-Nsx $nsx.NsxFiles[1]
    }
    It 'writes nothing for NSX without -NsxPolicy, and changes no other rules' {
        $plain = Invoke-Overview -Names $fleet
        $plain.NsxFiles.Count | Should -Be 0; $plain.NsxRules.Count | Should -Be 0
        $text = { param($r) $r.Rules | ForEach-Object { $_.Status, $_.Source, $_.Destination, $_.Protocol, $_.Port -join '|' } }
        (& $text $nsx) | Should -Be (& $text $plain)
    }
    It 'writes one file per step' {
        $nsx.NsxFiles | Split-Path -Leaf | Should -Match '^test-m01-firewall-\d{8}-\d{6}-nsx-(1-core|2-fleet)\.json$'
        @((Invoke-Overview -Parameters @{ NsxPolicy = 'Monitor' }).NsxFiles).Count | Should -Be 1
    }
    It 'refers only to groups and services in the same file' {
        foreach ($file in $core, $second) {
            foreach ($rule in $file.Rule.Values) {
                foreach ($path in @($rule.source_groups) + @($rule.destination_groups)) { if ($path -ne 'ANY') { $file.Group.Keys | Should -Contain $path } }
                foreach ($path in $rule.services) { if ($path -ne 'ANY') { $file.Service.Keys | Should -Contain $path } }
            }
            foreach ($group in $file.Group.Values) { $group.expression[0].ip_addresses | Should -Match '^[\d.]+([-/][\d.]+)?$' }
        }
    }
    It 'has the traffic inside one subnet that the sheet Rules leaves out' {
        Find-Rule $nsx 'SDDC Manager' 'vCenter Server' '443' | Should -BeNullOrEmpty
        $core.Rule['sddc-manager-to-vcenter-mgmt'].services | Should -Contain '/infra/services/vcf-tcp-443'
    }
    It 'puts the rules with a fleet component in the second step' {
        $second.Rule.Keys | Should -Contain 'operations-to-vcenter-mgmt'
        $core.Rule.Keys | Should -Not -Match '^operations|to-operations'
        $second.Group['/infra/domains/default/groups/vcf-operations'].expression[0].ip_addresses | Should -Be '203.0.113.130-203.0.113.133'
    }
    It 'uses the whole node pool as source for the VCF management services' {
        $sources = $core.Group['/infra/domains/default/groups/vcf-management-services'].expression[0].ip_addresses
        foreach ($address in '192.0.2.70-192.0.2.84', '192.0.2.91', '192.0.2.92') { $sources | Should -Contain $address }
        $core.Rule.Values.source_groups | Should -Not -Match 'identity-broker|for-logs'
        $core.Rule.Keys | Should -Contain 'management-services-internal'
    }
    It 'allows and logs everything else with Monitor, and leaves vCenter and NSX Manager out' {
        foreach ($id in 'last-core-from', 'last-core-to') { $core.Rule[$id].action | Should -Be 'ALLOW'; $core.Rule[$id].logged | Should -BeTrue }
        $last = $core.Group['/infra/domains/default/groups/vcf-segmented-core'].expression[0].ip_addresses
        $last | Should -Contain '192.0.2.10'
        $last | Should -Not -Match '^192\.0\.2\.(11|2[0-3])$'
        $core.Rule.Keys | Should -Not -Contain 'last-vcenter-to'
        foreach ($rule in $nsx.NsxRules) { $rule.Source.Id -match 'nsx-manager' -and $rule.Destination.Id -match 'esx|nsx-manager' | Should -BeFalse }
    }
    It 'reads the last rules after all others' {
        foreach ($file in $core, $second) {
            $last = $file.Policy.Values | Where-Object { $_.id -like 'vcf-last-*' }; $others = $file.Policy.Values | Where-Object { $_.id -notlike 'vcf-last-*' }
            $last.category | Should -Be 'Application'
            ($others.sequence_number | Measure-Object -Maximum).Maximum | Should -BeLessThan ($last.sequence_number | Measure-Object -Minimum).Minimum
        }
        $core.Policy['vcf-last-core'].sequence_number | Should -BeGreaterThan $second.Policy['vcf-step2-application'].sequence_number
    }
    It 'disables a rule with an open question' {
        $rule = $core.Rule.Values | Where-Object { $_.id -like 'vcenter-mgmt-to-sftp-backup-server-if-*' }
        $rule.disabled | Should -BeTrue
        $rule.notes | Should -BeLike 'Enable when: *'
    }
    It 'names what is missing, and does not write the JSON for Block' {
        $rule = $nsx.NsxRules | Where-Object Id -EQ 'management-workstations-to-sddc-manager'
        $rule.InJson | Should -Be 'No'; $rule.Gaps | Should -Be 'TO FILL IN: Management Workstations'
        $core.Rule.Keys | Should -Not -Contain $rule.Id
        $block = Invoke-Nsx @{ NsxPolicy = 'Block' }
        $block.NsxFiles.Count | Should -Be 0
        $block.Warnings -join ' ' | Should -BeLike '*JSON for NSX is not written*'
        Test-Path $block.File | Should -BeTrue
    }
    It 'changes only the last rules with Block' {
        $block = Read-Nsx (Invoke-Nsx @{ NsxPolicy = 'Block'; NsxAllowIncomplete = $true }).NsxFiles[0]
        $block.Rule.Keys | Sort-Object | Should -Be ($core.Rule.Keys | Sort-Object)
        foreach ($id in $block.Rule.Keys) { $block.Rule[$id].action | Should -Be $(if ($id -like 'last-*') { 'DROP' } else { 'ALLOW' }) }
    }
    It 'writes the JSON for Block when the addresses are known' {
        $path = Join-Path $TestDrive 'nsx-custom.json'
        $missing = @($nsx.NsxRules | Where-Object { $_.Enabled -and $_.Gaps -like '*TO FILL IN*' } | ForEach-Object { $_.Gaps -split "`n" } | Where-Object { $_ -like 'TO FILL IN*' } | ForEach-Object { $_ -replace '^TO FILL IN: ' } | Select-Object -Unique)
        $endpoints = @{}; foreach ($name in $missing) { $endpoints[$name] = @{ address = '198.51.100.200' } }
        @{ endpoints = $endpoints } | ConvertTo-Json -Depth 5 | Set-Content $path
        $addresses = @{ input_flt_def_vra_virtual_ip = '203.0.113.135'; input_flt_def_auto_sr_ip = '203.0.113.136'; input_flt_def_auto_node_pool_start_ip = '203.0.113.140'; input_flt_def_auto_node_pool_end_ip = '203.0.113.147'
            input_mgmt_az1_en1_mgmt_cidr = '192.0.2.26/27'; input_mgmt_az1_en2_mgmt_cidr = '192.0.2.27/27' }
        $block = Invoke-Nsx @{ NsxPolicy = 'Block'; CustomRulesPath = $path } $addresses
        @($block.NsxRules | Where-Object { $_.Enabled -and $_.Gaps } | ForEach-Object { "$($_.Id): $($_.Gaps)" }) | Should -BeNullOrEmpty
        $block.NsxFiles.Count | Should -Be 2
    }
    It 'gives vCenter its own last rules' {
        $file = Read-Nsx (Invoke-Nsx @{ NsxVCenter = 'Monitor'; NsxAllowIncomplete = $true; NsxPolicy = 'Block' }).NsxFiles[0]
        $file.Rule['last-vcenter-to'].action | Should -Be 'ALLOW'; $file.Rule['last-core-to'].action | Should -Be 'DROP'
        $file.Group['/infra/domains/default/groups/vcf-segmented-vcenter'].expression[0].ip_addresses | Should -Be '192.0.2.11'
    }
    It 'keeps the vCenter Servers of two domains apart' {
        $wld = Invoke-Nsx @{} @{ wld_domain_result = 'Included'; input_wld_nsxt_vip_ip = '203.0.113.80' }
        $file = Read-Nsx $wld.NsxFiles[0]
        $file.Group['/infra/domains/default/groups/vcf-vcenter-wld'].expression[0].ip_addresses | Should -Be '203.0.113.71'
        $file.Rule.Keys | Should -Contain 'sddc-manager-to-vcenter-wld'
        $file.Rule.Keys | Should -Contain 'sddc-manager-to-vcenter-mgmt'
    }
    It 'has a row on the sheet for every rule' {
        ([xml](Read-Entry $nsx.File 'xl/workbook.xml')).workbook.sheets.sheet.name | Should -Be @('Summary', 'Rules', 'Conditions', 'Endpoints', 'NSX rules')
        $sheet = [xml](Read-Entry $nsx.File 'xl/worksheets/sheet5.xml')
        @($sheet.worksheet.sheetData.row).Count | Should -Be ($nsx.NsxRules.Count + 1)
        $sheet.DocumentElement.InnerText | Should -BeLike '*last-fleet-to*'
    }
}

Describe 'The Excel file' {
    It 'has four sheets with well-formed XML and escaped text' {
        $result = Invoke-Overview -Names @{ input_mgmt_vc_ip = '192.0.2.11 <&>' }
        Split-Path $result.File -Leaf | Should -Match '^test-m01-firewall-\d{8}-\d{6}\.xlsx$'
        ([xml](Read-Entry $result.File 'xl/workbook.xml')).workbook.sheets.sheet.name | Should -Be @('Summary', 'Rules', 'Conditions', 'Endpoints')
        $rules = [xml](Read-Entry $result.File 'xl/worksheets/sheet2.xml')
        @($rules.worksheet.sheetData.row).Count | Should -Be ($result.Rules.Count + 1)
        $rules.DocumentElement.InnerText | Should -BeLike '*192.0.2.11 <&>*'
        $rules.DocumentElement.InnerText | Should -BeLike '*ProductChange Request*'
        foreach ($id in ($result.Rules.RuleIds -split "`n" | Select-Object -First 20)) { $rules.DocumentElement.InnerText | Should -Not -BeLike "*$id*" }
        foreach ($n in 1, 3, 4) { { [xml](Read-Entry $result.File "xl/worksheets/sheet$n.xml") } | Should -Not -Throw }
    }
}
