# VCF Deployment Toolkit

`New-VcfDeploymentSpec.ps1` reads a VMware Cloud Foundation 9.1.1 / 9.1.2 Planning and Preparation Workbook and generates the JSON files for the VCF Installer and SDDC Manager.

- The workbook (.xlsx) is read directly; Excel and extra modules are not needed.
- Inputs are found by their cell name (defined name in Excel). Cells without a name are found by their section and label. Moved rows and columns do not matter.
- Values that are not filled in are written as `MISSING: <what> ('<sheet>'!<cell>)` and listed in a report. Nothing is silently guessed.
- The script never starts a deployment and never stretches a cluster. It only changes something in SDDC Manager when you use `-Commit` (see below).

`New-VcfFirewallOverview.ps1` reads the same workbook and generates an Excel overview of the firewall rules the environment needs. It can also make the rules for micro-segmentation of the management VMs with NSX. See [Firewall overview](#firewall-overview).

`Test-VcfFirewallPorts.ps1` tests from the ESX hosts whether the firewall lets the vSAN and vSAN witness traffic through. See [Firewall port test](#firewall-port-test).

`Test-VcfHostConnectivity.ps1` tests from every ESX host whether it can ping vCenter and find vCenter, NSX Manager and VCF Operations in DNS. See [Ping and DNS test](#ping-and-dns-test).

`Start-VCFDeploymentToolkit.ps1` is a menu that asks what you want to do and starts the right script. You can also run each script on its own.

| Menu | Script |
|---|---|
| 1. Generate bringup JSON | `New-VcfDeploymentSpec.ps1`, task `Installer` |
| 2. Generate firewall rules | `New-VcfFirewallOverview.ps1` |
| 3. Test vSAN firewall ports | `Test-VcfFirewallPorts.ps1` |
| 4. Generate cluster stretch JSON | `New-VcfDeploymentSpec.ps1`, task `Commission` or `Stretch` |
| 5. Test connectivity and DNS | `Test-VcfHostConnectivity.ps1` |
| 6. Update port list | `Update-VcfFirewallRules.ps1` |

The menu follows the order of a deployment. Run step 3 again after the stretch: before that the AZ2 hosts have no vSAN port. To test AZ2 before the stretch, use [a temporary vSAN port](#before-the-stretch-a-temporary-vsan-port) on one host.

## Requirements

- Windows PowerShell 5.1 or PowerShell 7. Tested on Windows PowerShell 5.1 and on PowerShell 7 on Linux; not yet against a real environment.
- A filled-in VCF 9.1.1 / 9.1.2 Planning and Preparation Workbook from Broadcom. Save it in Excel first: the script reads the saved cell values.

## Quick start

```powershell
.\Start-VCFDeploymentToolkit.ps1
```

The menu starts with a short explanation. It asks only for the input the chosen task needs, shows the command line for next time and returns to the menu when the task is done. Press Tab to complete a path, and Shift+Tab to go back. To run the scripts without the menu:

```powershell
# Guided start for the JSON files only
.\New-VcfDeploymentSpec.ps1 -Menu

# Build the JSON files from the workbook only, without any network connection
.\New-VcfDeploymentSpec.ps1 -WorkbookPath .\pnp.xlsx -Offline

# Build the firewall overview
.\New-VcfFirewallOverview.ps1 -WorkbookPath .\pnp.xlsx

# Show which vSAN ports would be tested, and between which hosts
.\Test-VcfFirewallPorts.ps1 -WorkbookPath .\pnp.xlsx -PlanOnly

# Ping vCenter and test DNS from every ESX host
.\Test-VcfHostConnectivity.ps1 -WorkbookPath .\pnp.xlsx

# All parameters
Get-Help .\New-VcfDeploymentSpec.ps1 -Full
```

## Other workbook versions

The scripts use the cell names of the 9.1.1 / 9.1.2 workbook. When a cell name is not in your workbook, `New-VcfDeploymentSpec.ps1` looks for the section and label instead. The report then has a warning, `Cell names`, with the cells it used. Check those values.

A value that is found neither by name nor by label is `MISSING`, or keeps its default when it is optional. The warning `Cells not found` lists all of them.

The firewall overview uses only the cell names. It warns about every name it cannot find, for choices and for other values.

## Tasks

| `-Task` | Result |
|---|---|
| `Installer` | VCF Installer JSON for a new fleet (`VCF`), a new instance in an existing fleet (`VCF_EXTEND`) or deferred components (`VCF_COMPLETE`), as chosen in the workbook |
| `Commission` | JSON for the hosts of the second availability zone (AZ2) and their network pool |
| `Stretch` | JSON to stretch the management cluster, with IDs from SDDC Manager |
| `All` | Installer and Commission, plus Stretch when vSAN Stretched Cluster is set to Include in the workbook |
| (none) | Installer, plus Stretch when vSAN Stretched Cluster is set to Include in the workbook |

Without `-Offline` the script also reads SSL thumbprints and checks DNS, SDDC Manager and vCenter where the task needs them.

### Validating

```powershell
# Validate the installer spec on the VCF Installer, before bring-up
.\New-VcfDeploymentSpec.ps1 -WorkbookPath .\pnp.xlsx -Task Installer -ValidateInstallerSpec `
    -InstallerFqdn installer.example.com -InstallerCredential (Get-Credential admin@local)

# Validate the stretch spec on SDDC Manager, after commissioning the hosts
.\New-VcfDeploymentSpec.ps1 -WorkbookPath .\pnp.xlsx -Task Stretch -ValidateStretchSpec `
    -Credential (Get-Credential administrator@vsphere.local)
```

Validation is skipped while a spec still has `MISSING` values. Use `-SkipCertificateCheck` for self-signed certificates.

### Commissioning hosts

`-Task Commission` only validates the hosts on SDDC Manager. With `-Commit` it also creates the network pool if it does not exist and commissions the hosts. You confirm each change first; `-WhatIf` shows what would happen.

```powershell
.\New-VcfDeploymentSpec.ps1 -WorkbookPath .\pnp.xlsx -Task Commission -Commit
```

## Output

Every run writes its JSON files and a report (`<sddcId>-report.md`) to a new folder, `vcf-specs\<sddcId>-<yyyyMMdd-HHmmss>\`. Use `-OutputFolder` for another location and `-Overwrite` to write directly to that folder.

> **The JSON files can contain plain-text passwords.** Delete run folders you no longer need. `-RedactPasswords` also writes copies without passwords; the originals stay. `.gitignore` leaves `vcf-specs/` and `.xlsx` files out of this repository.

## Firewall overview

```powershell
.\New-VcfFirewallOverview.ps1 -WorkbookPath .\pnp.xlsx
```

The script combines the choices and addresses in the workbook with the [port list](firewall/README.md) and writes `vcf-specs\<domain>-firewall-<date>.xlsx`. It makes no network connections.

To update the port list or to add your own rules and addresses, see [Update the port list](#update-the-port-list).

| Sheet | Contents |
|---|---|
| Summary | Products and options read from the workbook, warnings, and what is not covered |
| Rules | Source, destination, addresses, protocol, ports and purpose. One row per flow, also when several products need it |
| Conditions | The questions the workbook does not answer, with the rules that depend on them |
| Endpoints | Every source and destination, with its address and the cell to fill in when it is missing |
| NSX rules | Only with `-NsxPolicy`. See [Micro-segmentation with NSX](#micro-segmentation-with-nsx) |

Each rule has a status:

| Status | Meaning |
|---|---|
| Required | Applies according to the workbook |
| Check | Applies, but the port or an endpoint is uncertain. The reason is in Remarks |
| Decide | Applies only if the condition is true, for example "DHCPv4 is used" |

Rules that stay within one subnet do not cross a firewall and are left out; the Summary sheet has the number. A rule is left out only when all its addresses are in one subnet of the workbook. To filter traffic inside a subnet too, use [`-NsxPolicy`](#micro-segmentation-with-nsx).

The vSAN witness is also an ESX host. For a stretched cluster the overview has its witness traffic rules and its ESX management rules: vCenter, SDDC Manager, DNS, NTP, management workstations, software depot, syslog, Active Directory and SNMP. Do not forget the firewall of the witness site.

### Witness traffic separation

The workbook does not say whether a stretched cluster separates the witness traffic from the vSAN traffic. The scripts assume that it does, as in the VCF design. For a cluster without it, use `-SharedWitnessTraffic`:

| | Default | `-SharedWitnessTraffic` |
|---|---|---|
| Hosts reach the witness from | their management address (vmk0) | their vSAN address |
| Stretch JSON, `witnessTrafficSharedWithVsanTraffic` | `false` | `true` |
| Witness rules in the firewall overview | management addresses of the hosts | vSAN addresses of the hosts |
| Firewall port test warns about | a host without a port for witness traffic | a host with one |

The scripts do not share the choice, so make the same one for `New-VcfDeploymentSpec.ps1`, `New-VcfFirewallOverview.ps1` and `Test-VcfFirewallPorts.ps1`. The menus ask for it. The report of the JSON files and the Summary sheet of the overview show which one was used.

An address that belongs in the workbook but is empty is written as `MISSING`. An address that is not a workbook value, such as a management workstation, is written as `TO FILL IN`.

The scripts do not read hidden sheets. The visible sheets do not say whether these products are deployed, so the Summary sheet shows them as `Unknown` and their rules are left out:

- vDefend: `products_vdefend`
- Live Recovery: `products_live_recovery`
- Data Services Manager: `products_dsm`
- Private AI: `products_private_ai`

Add the ones you deploy, for example `-IncludeProduct products_dsm, products_vdefend`.

Additional racks, additional clusters and disaster recovery sites are not covered. Review the overview before you use it for a firewall request.

> The overview contains addresses and host names of your environment. `.gitignore` leaves it out of this repository.

### Update the port list

```powershell
# Get the current list from Broadcom, show the differences and ask before writing
.\Update-VcfFirewallRules.ps1

# Only show the differences
.\Update-VcfFirewallRules.ps1 -WhatIf
```

The script shows which rules are added, changed and removed. New rules, and rules with another source or destination, get a note that starts with `Review:` and the status Check, because Broadcom does not publish when a rule applies.

Without internet access, save the list on another computer with `-SavePath .\broadcom-ports.json` and read it with `-InputPath .\broadcom-ports.json`.

Put your own rules, corrections and addresses in `firewall\custom-firewall-rules.json`. An update never changes that file. See [Own rules and corrections](firewall/README.md#own-rules-and-corrections).

> Broadcom's website has no documented API. The script uses the same address as the website, so it can stop working when Broadcom changes the site. The port list then stays as it is.

## Micro-segmentation with NSX

The NSX Distributed Firewall can filter the traffic of the VCF management VMs, also between two VMs in one VLAN. With `-NsxPolicy` the firewall overview gets a sheet `NSX rules`, and the same rules are written as JSON for the NSX Policy API.

```powershell
# Allow and log everything that no rule describes
.\New-VcfFirewallOverview.ps1 -WorkbookPath .\pnp.xlsx -NsxPolicy Monitor

# Block it
.\New-VcfFirewallOverview.ps1 -WorkbookPath .\pnp.xlsx -NsxPolicy Block
```

Only the last rules differ between the two. The rules for the normal firewall stay necessary: NSX does not filter the ESX hosts, and it works only after bring-up.

> The JSON has not been tried on a real NSX Manager yet. Use a test environment first.

### What you need

- A vDefend license. It is not part of VCF. NSX 9.1 also needs a [License Hub](https://knowledge.broadcom.com/external/article/446503/error-this-feature-is-not-supported-with.html) to use it. Add `-IncludeProduct products_vdefend` for its firewall rules.
- [NSX activated on the distributed port groups](https://techdocs.broadcom.com/us/en/vmware-cis/vcf/vcf-9-0-and-later/9-1/design/design-blueprints-for/security-modernization/vdefend-lateral-security/vcf-management-domain-security/planning-and-preparation-for-management-domain-security.html) of the management cluster. In a new VCF environment it is off, and VMs on a VLAN are then not filtered.
- Addresses for everything the workbook does not have, such as `Management Workstations`. Put them in [`firewall\custom-firewall-rules.json`](firewall/README.md#own-rules-and-corrections). NSX groups need IP addresses, so an NTP server with only a name has to be in there too.

### Which VMs

| VMs | Filtered |
|---|---|
| SDDC Manager, VCF Operations and its cloud proxy, VCF Automation, VCF management services, License Server, VCF Operations for Networks, Avi Controller, HCX Manager | Yes, when they are deployed |
| vCenter | Later, with `-NsxVCenter` |
| NSX Manager and NSX Edge nodes | Never. NSX excludes them itself |

Log Management and the Identity Broker run on the nodes of the VCF management services. Their traffic can come from any node, so the whole node pool is the source in those rules.

When the workbook deploys VCF Operations and VCF Automation later, on their own port group or NSX segment, there are two files: `-nsx-1-core.json` for after bring-up and `-nsx-2-fleet.json` for after the segment exists. Otherwise there is one file, `-nsx.json`.

### Order of work

1. Make the JSON with `-NsxPolicy Monitor` and send it to the NSX Manager of the **management domain**, also for the VMs of a workload domain.
2. Remove the management VMs, except vCenter, from the [excluded group that VCF makes](https://techdocs.broadcom.com/us/en/vmware-security-load-balancing/vdefend/design-library-for-vdefend/index/vdefend-firewall-for-small-deployments/vdefend-dfw-without-ssp/deployment/step-4.html) (Security > Distributed Firewall > Settings > User Excluded Groups). VCF 9.1 puts them there, and NSX filters and logs nothing for a VM in that group. Keep vCenter in it.
3. Look at the log for the tags `vcf-last-core` and `vcf-last-fleet`. Every hit is traffic without a rule. Add a rule to `custom-firewall-rules.json` when it belongs there, and make the JSON again.
4. When everything is deployed and the log stays empty, send the JSON of `-NsxPolicy Block`.
5. Do the same for vCenter: first `-NsxPolicy Block -NsxVCenter Monitor`, then remove vCenter from the excluded group, and at the end `-NsxVCenter Block`.

If Block stops something it should not, put the VM back in the excluded group or send the JSON of Monitor again. NSX Manager stays reachable, because NSX does not filter it.

### Send the JSON

It is one request, and you can repeat it: NSX updates the objects with the same ID.

```powershell
Invoke-RestMethod -Method Patch -Uri https://nsx01.example.com/policy/api/v1/infra -Authentication Basic `
    -Credential (Get-Credential admin) -ContentType 'application/json' -InFile .\test-m01-nsx-1-core.json   # PowerShell 7
```

```yaml
- ansible.builtin.uri:
    url: https://nsx01.example.com/policy/api/v1/infra
    method: PATCH
    user: "{{ nsx_user }}"
    password: "{{ nsx_password }}"
    force_basic_auth: true
    src: test-m01-nsx-1-core.json
    headers: { Content-Type: application/json }
```

NSX does not delete a rule that is no longer in the file. Everything the script makes has the tag `micro-segmentation` with the scope `vcf-deployment-tool`, so you can find and remove it.

### Good to know

- The column In JSON says whether a rule is in the file. `Disabled`: the rule depends on a condition; enable it in NSX when that is true. `Partly` and `No`: an address or port is missing, see the column Missing.
- With Block the JSON is not written while a rule you need misses an address. `-NsxAllowIncomplete` writes it anyway; NSX then blocks that traffic.
- Traffic between the nodes of one component is allowed on all ports.
- Rules that are only for the deployment are left out. Use Block after everything is deployed.
- The rules have IPv4 addresses. For internet addresses such as Broadcom's, give the address of your proxy or allow them yourself.
- Your own rules between two VMs that are not in the table above are not in the NSX rules.

## Firewall port test

```powershell
Install-Module Posh-SSH -Scope CurrentUser

# Explains the test and asks for the hosts
.\Test-VcfFirewallPorts.ps1

# Read the hosts and show the plan; nothing is sent
.\Test-VcfFirewallPorts.ps1 -WorkbookPath .\pnp.xlsx -PlanOnly

# Run the test
.\Test-VcfFirewallPorts.ps1 -WorkbookPath .\pnp.xlsx

# Without a workbook: give the management addresses yourself
.\Test-VcfFirewallPorts.ps1 -EsxHost 192.0.2.11, 192.0.2.12 -WitnessHost 203.0.113.11
```

The rules come from the [port list](firewall/README.md). With a workbook, the script takes the hosts and the witness from it, uses the rule numbers of the firewall overview, and checks whether vSAN uses the planned addresses. Without a workbook those checks are left out.

The script tests the vSAN rules between the availability zones, and between the hosts and the vSAN witness. It logs in to the hosts with SSH and captures packets on both ends. A port is open when the packet reaches the destination, so nothing has to listen there. Each direction is a separate test.

You need:

- SSH enabled on every ESX host and the witness, and an account that may log in, usually root. The script does not enable SSH.
- TCP 22 from your computer to the hosts and the witness.
- Permission from the network or security team: the test can look like a port scan.

Every host tells which vmkernel port vSAN uses. Traffic to the witness uses the port with the type `witness`, which is the management port vmk0 in VCF. When a host has no such port, vSAN uses the vSAN port; the script then warns, unless you use [`-SharedWitnessTraffic`](#witness-traffic-separation), and tests that port. It also warns when the address of a port is not in the workbook, because the firewall request is then wrong too.

| Result | Meaning |
|---|---|
| Open | The packet reached the destination, or there is a connection |
| Blocked | The packet left the source and did not reach the destination |
| Check | The packet arrived, but the expected answer did not; or large packets do not get through |
| Unknown | The test cannot tell, for example because the ESX firewall of the source does not allow the port. The report says why |
| Not tested | A host could not be reached or has no suitable vmkernel port |

The screen shows the result per pair of hosts: green is open, red is blocked, yellow needs a look. The last line is green only when everything could be tested and is open.

The report is `vcf-specs\<domain>-firewall-test-<date>.xlsx`. The sheet Blocked is ready for the firewall team. The `.log` file with the same name has the output of the hosts, for when a result looks wrong. With a workbook, the rule numbers are those of its firewall overview.

The script changes no settings on the hosts and leaves no files there, except with [a temporary vSAN port](#before-the-stretch-a-temporary-vsan-port). It listens to normal vSAN traffic first and sends test packets only for what that does not answer: a connection attempt, a few small UDP packets or a ping.

To try it on a cluster in one subnet, without a witness:

```powershell
.\Test-VcfFirewallPorts.ps1 -EsxHost 192.0.2.11, 192.0.2.12 -IncludeSameSubnet
```

> Tried on ESX 9.0.2 between two hosts in one subnet. Not yet tried against ESX 9.1, a real witness or a cluster behind a firewall.

### Before the stretch: a temporary vSAN port

Before a cluster is stretched, the hosts for availability zone 2 have only a management port. There is no vSAN port to test from. The script can make one on one of those hosts, and removes it after the test:

```powershell
.\Test-VcfFirewallPorts.ps1 -EsxHost 192.0.2.11 -WitnessHost 203.0.113.11 `
    -TemporaryVsanHost 192.0.2.21 -TemporaryVsanAddress 198.51.100.74/26 `
    -TemporaryVsanGateway 198.51.100.65 -TemporaryVsanVlan 1612
```

Started without parameters, the script asks for these values. `-PlanOnly` shows the plan and changes nothing.

- **When:** after ESX is installed and SSH is on, and before the host is commissioned. SDDC Manager expects a host with only its management port.
- **Address:** a vSAN address that is in the firewall request and that no host uses, such as the last one of the pool. The script stops when another host gets a ping answer from it, but a firewall can hide that answer.
- **Network card:** the port is made on the switch of the management port. When vSAN uses other network cards, give a free one with `-TemporaryVsanNic vmnic2`. The script then makes a temporary switch too.
- **Gateway:** the script first checks that the port finds its gateway. If not, it stops, because a missing VLAN would look like a firewall that blocks everything.
- **Witness:** traffic between the host and the witness is tested from the management port, as vSAN will do. With `-SharedWitnessTraffic` it uses the temporary port.
- **Removal:** everything has a name that starts with `vcf-test-` and is removed after the test, also after an error. If the connection is lost, the host removes it itself after some minutes. A restart of the host in that time stops this; then remove it by hand.
- **Large packets:** the port has the MTU of its switch, usually 1500. Test jumbo frames after the stretch.

The ESX firewall of a host without vSAN possibly does not let vSAN traffic out. Tests from that host then can give Unknown. Tests towards it do not have this problem.

> Only tried with simulated hosts. Try it on a test host first.

Only IPv4 is tested. The ESX management rules and the rules of the appliances are not tested. An address that is translated (NAT) between the hosts gives Blocked.

## Ping and DNS test

```powershell
Install-Module Posh-SSH -Scope CurrentUser

# Explains the test and asks for the input
.\Test-VcfHostConnectivity.ps1

# With a workbook: finds the hosts, names and planned addresses itself
.\Test-VcfHostConnectivity.ps1 -WorkbookPath .\pnp.xlsx

# Without a workbook
.\Test-VcfHostConnectivity.ps1 -EsxHost 192.0.2.11, 192.0.2.12 -VCenter vc01.example.com `
    -DnsName nsx01.example.com, nsx01a.example.com, ops01a.example.com
```

These are the tests VCF_007 (ping) and VCF_008 (DNS) of Broadcom's verification workbook, with some more checks. VCF_008 asks for a lookup from a client, so the computer where you run the script does the DNS tests too, with its own DNS settings.

The script logs in to every ESX host, and the vSAN witness when there is one, with SSH. It changes nothing there. SSH has to be enabled, as for the firewall port test.

| Test | What each host does |
|---|---|
| DNS | Looks up vCenter, NSX Manager (VIP and nodes) and VCF Operations (VIP and nodes) on each of its DNS servers |
| Reverse DNS | Looks up the address and checks that it gives the same name |
| Ping | Pings vCenter three times |

With a workbook the script also checks whether DNS gives the planned address, and whether the hosts use the planned DNS servers. Use `-Domain Wld` for the workload domain and `-DnsName` for more names.

| Result | Meaning |
|---|---|
| OK | The test gives the expected answer |
| Failed | There is no answer, or DNS does not know the name or the address |
| Check | There is an answer, but not the expected one; or a part of the pings is lost |
| Unknown | The test cannot tell. The report says why |

The report is `vcf-specs\<domain>-connectivity-test-<date>.xlsx`, with a `.log` file that has the output of the hosts.

> Version 1.0 was tried on two real ESX hosts without a workbook, with all tests OK. A failing test and a run with a workbook have only been tried on simulated hosts. Only IPv4 addresses are tested.

## Not supported yet

For the JSON files:

- LAG uplinks
- NFS and FC as principal storage
- Dual stack (IPv4 and IPv6)
- Reusing existing vCenter, NSX or VCF Operations components in a new fleet
- Deferred components on NSX segments

A dedicated VCF management network is written as network type `FLEET_MANAGEMENT`. It is in the API schema but not in Broadcom's examples, so check it with the installer validation, or use `-VcfManagementNetworkAs XRegion`.

## Tests

The tests need [Pester](https://pester.dev) 5. They generate small workbooks with fictional data and run the scripts without connecting to anything, so they need no Broadcom workbook and no environment.

```powershell
Install-Module Pester -MinimumVersion 5.0 -Scope CurrentUser -SkipPublisherCheck
Invoke-Pester .\tests
```

They do not cover the parts that connect to SDDC Manager, vCenter or the VCF Installer. The firewall port test and the ping and DNS test run against simulated ESX hosts.

## License

[MIT](LICENSE)
