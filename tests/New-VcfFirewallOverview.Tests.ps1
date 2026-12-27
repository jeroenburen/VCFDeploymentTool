#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Runs the script with the real port list on a small generated workbook. All data is fictional.

BeforeAll {
    . (Join-Path $PSScriptRoot 'TestWorkbook.ps1')
    $ScriptFile = Join-Path (Split-Path $PSScriptRoot -Parent) 'New-VcfFirewallOverview.ps1'

    # Keys on the ACL sheet, in the order of the real workbook but not on its rows; the script looks them up by name.
    $AclValues = [ordered]@{
        products_sddc_manager = 'Included'; products_vcf_ms = 'Included'; products_vcenter = 'Included'; products_esxi = 'Included'; products_nsx_manager = 'Included'
        products_vsan = 'Included'; products_mgmt_nsx_edge = 'Excluded'; products_wld_nsx_edge = 'Excluded'; products_avi_load_balancer = 'Excluded'
        products_vcf_operations = 'Included'; products_vcf_automation = 'Excluded'; products_vcf_ops_logs = 'Excluded'; products_vcf_ops_networks = 'Excluded'
        products_vcf_vidb = 'Excluded'; products_vks = 'Included'; products_hcx = 'Excluded'; products_vdefend = 'Excluded'; products_live_recovery = 'Excluded'
        products_dsm = 'Excluded'; products_private_ai = 'Excluded'
        condition_mgmt_vsan_witness = 'false'; condition_mgmt_nsx_federation = 'false'; condition_active_directory = 'false'
        ip_sddc_mgr = '192.0.2.10'; ip_mgmt_vc = '192.0.2.11'
        ip_mgmt_nsxt_vip = '192.0.2.20'; ip_mgmt_nsxt_mgra = '192.0.2.21'; ip_mgmt_nsxt_mgrb = '192.0.2.22'; ip_mgmt_nsxt_mgrc = '192.0.2.23'
        ip_mgmt_nsx_en1 = ''; ip_mgmt_nsx_en2 = ''; ip_dns1 = '192.0.2.4'; ip_dns2 = ''; ip_ntp1 = 'ntp1.example.com'; ip_ntp2 = ''
        ip_ops_vip = '192.0.2.30'; ip_ops_nodea = '192.0.2.31'; ip_ops_nodeb = '192.0.2.32'; ip_ops_nodec = '192.0.2.33'; ip_ops_proxy = '192.0.2.34'
        ip_lc = ''; fqdn_lc = 'license01.example.com'; ip_vcfa_vip = '192.0.2.35'; ip_vcfa_sr = ''; ip_vcfa_pool_start = '192.0.2.85'; ip_vcfa_pool_end = '192.0.2.89'
        ip_vcfms_pool_start = '192.0.2.70'; ip_vcfms_pool_end = '192.0.2.84'; ip_vidb_vip = ''; ip_mgmt_witness = ''
        fqdn_mgmt_supvr_api = 'supervisor01.example.com'
        ip_mgmt_esxi_hosts = '192.0.2.101,192.0.2.102'; subnet_mgmt_esxi_mgmt = '192.0.2.0/24'
        ip_mgmt_vmotion_pool_start = '198.51.100.10'; ip_mgmt_vmotion_pool_end = '198.51.100.17'; subnet_mgmt_vmotion = '198.51.100.0/26'
        ip_mgmt_vsan_pool_start = ''; ip_mgmt_vsan_pool_end = ''; subnet_mgmt_vsan = '198.51.100.64/26'
        ip_wld_vc = '203.0.113.11'; ip_wld_esxi_hosts = ''; subnet_wld_esxi_mgmt = '203.0.113.0/26'
    }
    $NameValues = @{
        mgmt_domain_deployment_type_chosen = 'VMware Cloud Foundation'; vcf_granular_option_chosen = 'Deploy a new VCF fleet'; input_mgmt_sddc_domain = 'test-m01'
        mgmt_domain_vcf_automation_later_chosen = 'Unselected'; mgmt_domain_ops_automation_later_chosen = 'Unselected'; mgmt_domain_vcf_operations_ha_mode_chosen = 'High Availability (Three-Node)'
        mgmt_stretched_cluster_result = 'Excluded'; wld_domain_result = 'Excluded'; wld_principal_storage_chosen = 'vSAN-ESA'
        mgmt_supervisor_result = 'Excluded'; wld_iaas_result = 'Excluded'; mgmt_hcx_result = 'Excluded'; flt_vidb_identity_provider_chosen = 'AD/LDAP'; flt_vidb_result = 'Excluded'
        input_mgmt_vc_ip = ''; flt_vidb_vip_ip = 'Value Missing'; input_flt_fc_ip = '192.0.2.40'; input_vcf_installer_ip = '192.0.2.9'
    }

    function Invoke-Overview {
        # Builds a workbook with changed ACL keys and named values, and returns the result of the script.
        param([hashtable]$Acl = @{}, [hashtable]$Names = @{}, [hashtable]$Parameters = @{}, [string[]]$AclColumns = @('A', 'B', 'D'), [string]$RuntimeIp)
        $folder = Join-Path $TestDrive ([guid]::NewGuid().ToString())
        $sheets = [ordered]@{ 'VCF ACL Summary' = @{}; 'Values & names' = @{} }
        $row = 2; $keyColumn, $valueColumn, $sourceColumn = $AclColumns
        $sheets['VCF ACL Summary']["${keyColumn}2"] = 'Key  (acl_*_calc Named Range)'; $sheets['VCF ACL Summary']["${valueColumn}2"] = 'Value'; $sheets['VCF ACL Summary']["${sourceColumn}2"] = 'Source / Notes'
        if ($RuntimeIp) { $sheets['Deploy Management Domain'] = @{ P90 = $RuntimeIp; Q90 = 'VCF services runtime for VCF Automation' } }
        foreach ($key in $AclValues.Keys) {
            $row++
            $sheets['VCF ACL Summary']["$keyColumn$row"] = $key
            $sheets['VCF ACL Summary']["$valueColumn$row"] = if ($Acl.ContainsKey($key)) { $Acl[$key] } else { $AclValues[$key] }
            $sheets['VCF ACL Summary']["$sourceColumn$row"] = switch ($key) { 'ip_mgmt_vc' { 'mgmt_vc_ip' } 'subnet_mgmt_vsan' { 'mgmt_az1_vsan_cidr' } default { '' } }
        }
        $all = $NameValues.Clone(); foreach ($key in $Names.Keys) { $all[$key] = $Names[$key] }
        $defined = @{}; $row = 0
        foreach ($key in $all.Keys) { $row++; $sheets['Values & names']["C$row"] = $all[$key]; $defined[$key] = "'Values & names'!`$C`$$row" }
        [void](New-Item -ItemType Directory -Path $folder)
        Write-TestWorkbook -Path (Join-Path $folder 'workbook.xlsx') -Sheets $sheets -Names $defined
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

Describe 'Moved cells' {
    It 'finds the columns of the ACL sheet by their headers' {
        $moved = Invoke-Overview -AclColumns 'C', 'D', 'F'
        ($moved.Rules | ConvertTo-Json -Depth 5) -replace "!\w+", '' | Should -Be (((Invoke-Overview).Rules | ConvertTo-Json -Depth 5) -replace "!\w+", '')
    }
    It 'finds the address of the VCF Automation services runtime by its note' {
        $result = Invoke-Overview -RuntimeIp '192.0.2.36'
        ($result.Endpoints | Where-Object { $_.Address -like '*192.0.2.36*' }) | Should -Not -BeNullOrEmpty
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
        (Find-Rule $result 'ESX vMotion' 'ESX vMotion' '8000').SourceAddress | Should -Be '198.51.100.10-198.51.100.17'
        (Find-Rule $result 'ESX vSAN' 'ESX vSAN' '2233').SourceAddress | Should -Be '198.51.100.64/26'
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
    It 'includes VCF Automation when it is deployed at bring-up, unlike the ACL sheet' {
        $result.Products.products_vcf_automation.Mgmt | Should -BeTrue
        ($result.Endpoints | Where-Object Name -EQ 'VCF Automation').Address | Should -BeLike "192.0.2.35*192.0.2.85-192.0.2.89*"
    }
}

Describe 'Workbook choices' {
    It 'reports a missing address with the cell to fill in' {
        $result = Invoke-Overview -Acl @{ ip_mgmt_vc = '' }
        $endpoint = $result.Endpoints | Where-Object Name -EQ 'vCenter Server'
        $endpoint.Address | Should -Be 'MISSING: mgmt vc'
        $endpoint.Where | Should -Match "^'Values & names'!C\d+$"
        $result.Warnings | Should -Contain "$(@($result.Endpoints | Where-Object Address -Like '*MISSING:*').Count) endpoint(s) miss an address that belongs in the workbook. See MISSING on the Endpoints sheet."
    }
    It 'does not ask for the extra nodes of a single-node deployment' {
        $nodes = @{ ip_mgmt_nsxt_mgrb = ''; ip_mgmt_nsxt_mgrc = '' }
        ((Invoke-Overview -Acl $nodes).Endpoints | Where-Object Name -EQ 'NSX Manager').Complete | Should -BeFalse
        ((Invoke-Overview -Acl $nodes -Names @{ mgmt_domain_vcf_operations_ha_mode_chosen = 'Simple (Single-Node)' }).Endpoints | Where-Object Name -EQ 'NSX Manager').Complete | Should -BeTrue
    }
    It 'calculates a subnet from the gateway, because the ACL sheet assumes a /24' {
        $result = Invoke-Overview -Acl @{ subnet_mgmt_vsan = '198.51.100.0/26' } -Names @{ input_mgmt_az1_vsan_gateway_cidr = '198.51.100.65/26' }
        (Find-Rule $result 'ESX vSAN' 'ESX vSAN' '2233').SourceAddress | Should -Be '198.51.100.64/26'
    }
    It 'writes consecutive hosts as a range' {
        $result = Invoke-Overview -Acl @{ ip_mgmt_esxi_hosts = '192.0.2.101,192.0.2.102,192.0.2.103,192.0.2.110' }
        ($result.Endpoints | Where-Object Name -EQ 'ESX').Address | Should -Be "192.0.2.101-192.0.2.103`n192.0.2.110"
    }
    It 'keeps the domains apart' {
        $result = Invoke-Overview -Names @{ wld_domain_result = 'Included'; wld_principal_storage_chosen = 'NFSv3' }
        (Find-Rule $result 'ESX' 'vCenter Server' '443' 'Mgmt').DestinationAddress | Should -Be '192.0.2.11'
        $wld = Find-Rule $result 'ESX' 'vCenter Server' '443' 'Wld'
        $wld.DestinationAddress | Should -Be '203.0.113.11'
        $wld.SourceAddress | Should -Be '203.0.113.0/26'
        Find-Rule $result 'ESX vSAN' 'ESX vSAN' '2233' 'Wld' | Should -BeNullOrEmpty
    }
    It 'adds the second availability zone and the witness for a stretched cluster' {
        $names = @{ mgmt_stretched_cluster_result = 'Included'; mgmt_az2_host1_mgmt_ip = '203.0.113.101'; mgmt_az2_host2_mgmt_ip = '203.0.113.102'; mgmt_az2_vmotion_cidr = '203.0.113.128/26' }
        $result = Invoke-Overview -Names $names
        (Find-Rule $result 'ESX' 'vCenter Server' '443').SourceAddress | Should -Be "192.0.2.101`n192.0.2.102`n203.0.113.101`n203.0.113.102"
        (Find-Rule $result 'ESX vMotion' 'ESX vMotion' '8000').SourceAddress | Should -Be "198.51.100.10-198.51.100.17`n203.0.113.128/26"
        (Find-Rule $result 'vSAN Witness' 'ESX vSAN' '2233').SourceAddress | Should -Be 'MISSING: mgmt witness'
    }
    It 'treats Active Directory as <Status> when authentication is <Result>' -TestCases @(
        @{ Result = 'Included'; Provider = 'AD/LDAP'; Status = 'Required' }
        @{ Result = 'Excluded'; Provider = 'AD/LDAP'; Status = 'Decide' }
        @{ Result = 'Included'; Provider = 'Open LDAP'; Status = $null }
    ) {
        param($Result, $Provider, $Status)
        $overview = Invoke-Overview -Acl @{ ip_vidb_vip = '192.0.2.41' } -Names @{ flt_vidb_vip_ip = '192.0.2.41'; flt_vidb_result = $Result; flt_vidb_identity_provider_chosen = $Provider }
        (Find-Rule $overview 'VCF Identity Broker' 'Microsoft Active Directory*' '3269').Status | Should -Be $Status
    }
    It 'follows -IncludeProduct and -ExcludeProduct' {
        $result = Invoke-Overview -Parameters @{ IncludeProduct = 'products_live_recovery'; ExcludeProduct = 'products_vcf_operations' }
        (Find-Rule $result '*Proxy appliance' '*' '433').Remarks | Should -BeLike '*possibly a typo for 443*'
        $result.Rules.Product | Should -Not -Contain 'VCF Operations'
        { Invoke-Overview -Parameters @{ IncludeProduct = 'products_other' } } | Should -Throw "Unknown product*"
    }
    It 'stops when the workbook has no calculated values' {
        { Invoke-Overview -Acl @{ products_sddc_manager = '' } } | Should -Throw '*has no calculated values*'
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

Describe 'The Excel file' {
    It 'has four sheets with well-formed XML and escaped text' {
        $result = Invoke-Overview -Acl @{ ip_mgmt_vc = '192.0.2.11 <&>' }
        Split-Path $result.File -Leaf | Should -Match '^test-m01-firewall-\d{8}-\d{6}\.xlsx$'
        ([xml](Read-Entry $result.File 'xl/workbook.xml')).workbook.sheets.sheet.name | Should -Be @('Summary', 'Rules', 'Conditions', 'Endpoints')
        $rules = [xml](Read-Entry $result.File 'xl/worksheets/sheet2.xml')
        @($rules.worksheet.sheetData.row).Count | Should -Be ($result.Rules.Count + 1)
        $rules.DocumentElement.InnerText | Should -BeLike '*192.0.2.11 <&>*'
        foreach ($n in 1, 3, 4) { { [xml](Read-Entry $result.File "xl/worksheets/sheet$n.xml") } | Should -Not -Throw }
    }
}
