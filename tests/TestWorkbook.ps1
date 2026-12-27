# Builds a small .xlsx with the rows of the Planning and Preparation Workbook that the script reads.
# All data is fictional: example.com names, documentation IP ranges (RFC 5737) and made-up passwords.
#
# Row format: <row>|<label>|<value>|<note>. A line with only a row and a label is a section header.

$TestRows = @{
    'Deploy Management Domain'    = @'
31|I have an existing VCF Operations 9.1 instance|Unselected
32|I have an existing vCenter instance|Unselected
34|I have an existing VCF Automation Instance or I will deploy later|Unselected
36|Scale Options
39|Deployment model|High Availability (Three-Node)
40|Size|Medium
42|Network Options
45|VM management network|Use a separate dedicated network
46|VCF management network|Use VM management network
47|Deploy VCF Operatons and VCF Auto to a specific vDPG or NSX segment|Unselected
48|IP Scheme
49|Dual stack networking|Unselected
52|VPC Network Configuration
54|VPC Gateway Connectivity|Centralized connectivity
56|Storage Options
59|Storage Option|vSAN-ESA
60|Activate vSAN Data-in-Transit encryption|Unselected
65|General Information
68|Version|9.1.2.0
69|VCF Instance Name|Test Instance
70|Management domain name|test-m01
71|Enable Customer Experience Improvement Program (CEIP)|Unselected
72|DNS
73|Server #1|192.0.2.4
74|Server #2|192.0.2.5
75|NTP
76|Server #1|ntp1.example.com
78|DNS suffix
79|Default hostname DNS suffix|example.com
80|Autogenerate password
81|Auto-generate passwords|Unselected
84|Add Hosts
86|ESX Root Password|Fictional-Esx-01!
87|Host #1 FQDN|az1-esx01.example.com
88|Host #2 FQDN|az1-esx02.example.com
89|Host #3 FQDN|az1-esx03.example.com
90|Host #4 FQDN|az1-esx04.example.com
105|ESX Management Network
107|VLAN ID|101
108|MTU|1500
109|IPv4 gateway (CIDR notation)|192.0.2.1/26
111|VM Management Network
112|VLAN ID|102
113|MTU|1500
114|IPv4 gateway (CIDR notation)|192.0.2.65/26
116|VCF Management Network
117|VLAN ID|103
118|MTU|1500
119|IPv4 gateway (CIDR notation)|192.0.2.129/26
121|VCF Management Services IP Range
122|IPv4 address Range From|192.0.2.70
123|IPv4 address Range To|192.0.2.84
126|VCF Automation IP Range
127|IPv4 address Range From|192.0.2.85
128|IPv4 address Range To|192.0.2.89
129|vMotion Network
130|VLAN ID|104
131|MTU|9000
132|IPv4 Gateway (CIDR notation)|198.51.100.1/26
133|IPv4 address Range From|198.51.100.10
134|IPv4 address Range To|198.51.100.17
137|vSAN Network
138|VLAN ID|105
139|MTU|9000
140|IPv4 Gateway (CIDR notation)|198.51.100.65/26
141|IPv4 address Range From|198.51.100.70
142|IPv4 address Range To|198.51.100.77
151|Host Overlay Network
152|VLAN ID|106
153|Gateway CIDR|198.51.100.129/26
154|IP Assignment (TEP)|IP Pool
155|IP address Range From|198.51.100.140
156|IP address Range To|198.51.100.155
161|VCF Operations
162|Primary node FQDN|ops01a.example.com
163|Replica node FQDN|ops01b.example.com
164|Data node FQDN|ops01c.example.com
165|Administrator Password|Fictional-Ops-01!
166|Primary Node Root Password|Fictional-OpsRoot-01!
169|Load Balancer
170|Load Balancer FQDN|ops01.example.com
171|VCF Management Services
172|Fleet components FQDN|fleet01.example.com
173|Instance components FQDN|instance01.example.com
174|Identity Broker FQDN|idb01.example.com
175|VCF services runtime FQDN|runtime01.example.com
176|System User password (vmware-system-user)|Fictional-System-01!
177|Internal cluster CIDR IPv4|198.18.0.0/15
178|Cloud Proxy
179|FQDN|proxy01.example.com
180|Root Password|Fictional-Proxy-01!
181|License Server
182|FQDN|license01.example.com
184|VCF Automation
187|VCF Automation FQDN|auto01.example.com
188|VCF services runtime FQDN|auto-runtime01.example.com
189|Administrator Password|Fictional-Auto-01!
190|Internal Cluster CIDR IPv4|240.0.0.0/15
191|Node Prefix|test-auto
193|vCenter
196|Appliance FQDN|vc01.example.com
197|Datacenter Name|test-m01-dc01
198|Cluster Name|test-m01-cl01
199|Domain Name|vsphere.local
201|Administrator Password|Fictional-Sso-01!
202|Root Password|Fictional-Vc-01!
204|Storage
207|Datastore Name|test-m01-vsan01
215|Distributed Switch Profile
218|Selected Profile|NSX Traffic Separation
221|Primary Distributed Switch
223|Distributed Switch Name|test-vds01
224|MTU|9000
225|Type|VDS Uplinks
230|Number of Uplinks|2
231|uplink1|vmnic0
232|uplink2|vmnic1
233|Secondary Distributed Switch Name
234|Distributed Switch Name|test-vds02
235|MTU|9000
236|Type|VDS Uplinks
241|Number of Uplinks|2
242|uplink1|vmnic2
243|uplink2|vmnic3
255|Network Traffic: ESX Management
256|Distributed PortGroup Name|pg-esx-mgmt|Portgroup will be created on Primary Distributed Switch
257|Load Balancing|Route Based on Physical NIC Load
258|uplink1|Active
259|uplink2|Standby
260|Network Traffic: VM Management
261|Distributed PortGroup Name|pg-vm-mgmt|Portgroup will be created on Primary Distributed Switch
265|Network Traffic: VCF Management
266|Distributed PortGroup Name|pg-vcf-mgmt|Portgroup will be created on Primary Distributed Switch
270|Network Traffic: vMotion
271|Distributed PortGroup Name|pg-vmotion|Portgroup will be created on Primary Distributed Switch
275|Network Traffic: vSAN
276|Distributed PortGroup Name|pg-vsan|Portgroup will be created on Primary Distributed Switch
285|Network Traffic: NSX
286|Apply default operation mode configured in NSX Manager|Selected|Overlay Traffic will be configured on Secondary Distributed Switch
288|Load Balancing|Route Based on the Source of the Port ID
289|uplink1|Active
290|uplink2|Active
292|NSX Manager
295|Cluster FQDN|nsx01.example.com
296|Appliance 1 FQDN|nsx01a.example.com
297|Appliance 2 FQDN|nsx01b.example.com
298|Appliance 3 FQDN|nsx01c.example.com
299|Administrator Password|Fictional-Nsx-01!
300|Root Password|Fictional-NsxRoot-01!
301|Audit Password|Fictional-NsxAudit-01!
308|SDDC Manager
312|Appliance FQDN|sddc01.example.com
313|Root Password|Fictional-Sddc-01!
314|VCF Password|Fictional-SddcVcf-01!
315|Administrator Password|Fictional-SddcAdmin-01!
319|Customize appliance sizing during install.|Unselected
327|NSX Manager
328|Appliance Size|Large
'@
    'Configure Management Domain' = @'
331|Create Network Pool {vCenter}
333|VCF Network Pool  Type|Create a new VCF Network Pool
334|Network Pool Name|test-az2-pool
335|vMotion Network
336|VLAN ID|204
337|MTU|9000
338|Network|203.0.113.0
339|Subnet Mask|255.255.255.192
340|Default Gateway|203.0.113.1
341|IP Range Start:|203.0.113.10
342|IP Range End:|203.0.113.17
343|vSAN Network
344|VLAN ID|205
345|MTU|9000
346|Network|203.0.113.64
347|Subnet Mask|255.255.255.192
348|Default Gateway|203.0.113.65
349|IP Range Start:|203.0.113.70
350|IP Range End:|203.0.113.77
361|Commission Hosts
363|Host 1|az2-esx01.example.com
364|Host 2|az2-esx02.example.com
365|Host 3|az2-esx03.example.com
366|Host 4|az2-esx04.example.com
379|Storage Type|vSAN
380|vSAN Type|vSAN HCI
381|vSAN ESA|Selected
382|Network Pool Name|test-az2-pool
383|User Name|root
384|Password|Fictional-Az2-01!
428|Stretch a Cluster
429|az2-esx01.example.com|00000000-0000-4000-8000-000000000001|<ESX host 1 ID>
430|az2-esx02.example.com|00000000-0000-4000-8000-000000000002|<ESX host 2 ID>
431|az2-esx03.example.com|00000000-0000-4000-8000-000000000003|<ESX host 3 ID>
432|az2-esx04.example.com|00000000-0000-4000-8000-000000000004|<ESX host 4 ID>
445|NSX Host Overlay Network Profile Name|test-az2-profile
447|NSX Host Overlay Network Pool Name|test-az2-tep-pool
448|NSX Host Overlay Uplink Profile Name|test-az2-uplink-profile
449|AZ2 Host Overlay VLAN ID|206
450|AZ2 Host Overlay Default Gateway|203.0.113.129
451|AZ2 Host Overlay CIDR Notation|203.0.113.128/26
453|IP Range Start:|203.0.113.140
454|IP Range End:|203.0.113.155
455|Witness FQDN|witness01.example.com
456|Witness Subnet|203.0.113.192/26
457|Witness IP Address|203.0.113.200
458|Management Cluster SDDC ID|00000000-0000-4000-8000-0000000000c1
'@
    'Deploy Fleet Management Day-N' = @'
13|SDDC Manager FQDN|sddc01.example.com
14|SSO Administrator username|administrator@vsphere.local
15|SSO Administrator password|Fictional-Sso-01!
16|Autogenerate password|Unselected
17|Scale options
18|Deployment model|Simple (Single-Node)
19|Size|Small
20|VCF Operations
21|Primary node FQDN|ops01a.example.com
22|Admin Password|Fictional-Ops-01!
23|Primary node Root Password|Fictional-OpsRoot-01!
24|Cloud Proxy
25|FQDN|proxy01.example.com
26|Root Password|Fictional-Proxy-01!
27|License Server
28|FQDN|license01.example.com
29|VCF Automation
30|Skip VCF Automation|Selected
'@
}

function New-TestWorkbook {
    # -Changes overrides cells, for example @{ 'Deploy Management Domain' = @{ L70 = 'other' } }; '' empties a cell.
    param([Parameter(Mandatory)][string]$Path, [hashtable]$Changes = @{})

    $columns = @{
        'Deploy Management Domain'      = 'J', 'K', 'L', 'M'
        'Configure Management Domain'   = 'B', 'C', 'D', 'E'
        'Deploy Fleet Management Day-N' = 'B', 'C', 'D', 'E'
    }
    $sheets = [ordered]@{
        'VCF & VVF Planning'            = @{ J16 = '9.1.2.0'; J17 = 'VMware Cloud Foundation'; J19 = 'Deploy a new VCF fleet' }
        'Deploy Management Domain'      = @{}
        'Configure Management Domain'   = @{ B13 = 'Exclude'; B17 = 'Exclude' }
        'Deploy Fleet Management Day-N' = @{ B7 = 'Shared Management Network' }
    }
    foreach ($name in $TestRows.Keys) {
        $label, $sample, $value, $note = $columns[$name]
        foreach ($line in ($TestRows[$name] -split '\r?\n')) {
            $f = $line.Split('|'); $r = $f[0]
            $sheets[$name]["$label$r"] = $f[1]
            if ($f.Count -gt 2) { $sheets[$name]["$sample$r"] = 'sample'; $sheets[$name]["$value$r"] = $f[2] }
            if ($f.Count -gt 3) { $sheets[$name]["$note$r"] = $f[3] }
        }
    }
    foreach ($name in $Changes.Keys) { foreach ($ref in $Changes[$name].Keys) { $sheets[$name][$ref] = $Changes[$name][$ref] } }
    Write-TestWorkbook -Path $Path -Sheets $sheets
}

function Write-TestWorkbook {
    # Writes sheets, as ordered hashtables of cell and text, to an .xlsx. -Names are defined names: name = 'Sheet'!$A$1.
    param([Parameter(Mandatory)][string]$Path, [Parameter(Mandatory)]$Sheets, [hashtable]$Names = @{})

    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $main = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
    $rel = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
    $escape = { param($s) [System.Security.SecurityElement]::Escape($s) }
    $shared = New-Object System.Collections.Generic.List[string]
    $sheetXml = ''; $relXml = ''; $files = @{}
    $n = 0
    foreach ($name in $sheets.Keys) {
        $n++
        $sheetXml += '<sheet name="{0}" sheetId="{1}" r:id="rId{1}"/>' -f (& $escape $name), $n
        $relXml += '<Relationship Id="rId{0}" Type="{1}/worksheet" Target="worksheets/sheet{0}.xml"/>' -f $n, $rel
        $rows = ''
        foreach ($g in ($sheets[$name].Keys | Group-Object { [int]($_ -replace '\D', '') } | Sort-Object { [int]$_.Name })) {
            $cells = ''
            foreach ($ref in ($g.Group | Sort-Object)) {
                if ($sheets[$name][$ref] -eq '') { continue }
                $cells += '<c r="{0}" t="s"><v>{1}</v></c>' -f $ref, $shared.Count
                $shared.Add('<si><t>{0}</t></si>' -f (& $escape $sheets[$name][$ref]))
            }
            $rows += '<row r="{0}">{1}</row>' -f $g.Name, $cells
        }
        $files["xl/worksheets/sheet$n.xml"] = "<worksheet xmlns=""$main""><sheetData>$rows</sheetData></worksheet>"
    }
    $nameXml = -join ($Names.Keys | ForEach-Object { '<definedName name="{0}">{1}</definedName>' -f $_, (& $escape $Names[$_]) })
    if ($nameXml) { $nameXml = "<definedNames>$nameXml</definedNames>" }
    $files['xl/workbook.xml'] = "<workbook xmlns=""$main"" xmlns:r=""$rel""><sheets>$sheetXml</sheets>$nameXml</workbook>"
    $files['xl/_rels/workbook.xml.rels'] = "<Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">$relXml</Relationships>"
    $files['xl/sharedStrings.xml'] = "<sst xmlns=""$main"">$(-join $shared)</sst>"

    $zip = [System.IO.Compression.ZipFile]::Open($Path, 'Create')
    try {
        foreach ($file in $files.Keys) {
            $writer = New-Object System.IO.StreamWriter($zip.CreateEntry($file).Open())
            try { $writer.Write($files[$file]) } finally { $writer.Dispose() }
        }
    }
    finally { $zip.Dispose() }
}
