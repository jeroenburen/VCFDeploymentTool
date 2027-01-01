# Firewall rules for VCF 9.1

`vcf-9.1-firewall-rules.json` holds the network ports for VCF 9.1: source, destination, port, protocol and the condition under which a rule applies. It is the data behind `New-VcfFirewallOverview.ps1`. It contains no addresses of an environment, only the names of the workbook keys that hold them.

The ports come from [VMware Ports and Protocols](https://ports.broadcom.com/) for VCF 9.1 (exact product selection in `source.url`, retrieved 2026-12-27). Each rule keeps the Broadcom `id`. Broadcom's service descriptions are not copied. The conditions and the mapping to the workbook are our own interpretation, not Broadcom's.

`Update-VcfFirewallRules.ps1` in the folder above updates the file. It replaces the fields that come from Broadcom (`product` up to `purpose` in the table below) and keeps the rest. Changes you make by hand to Broadcom's fields are lost at the next update, so put them in `custom-firewall-rules.json`.

## Own rules and corrections

Copy `custom-firewall-rules.example.json` to `custom-firewall-rules.json` and change it. `New-VcfFirewallOverview.ps1` reads it together with the port list. Git ignores the file, because it can contain addresses of your environment.

| Part | Use |
|---|---|
| `endpoints` | An `address` (or a list) for a source or destination: your own, or one from the port list that is not in the workbook, such as `Management Workstations`. It replaces the workbook address in every domain |
| `rules` | Your own rules: `source`, `destination`, `ports` and `protocols`, and optionally `purpose`, `condition` and `note`. Without a `condition` the rule always applies |
| `corrections` | Changes to a rule from the port list, by `id`: the new value of a field, or `"exclude": true` to leave the rule out. `reason` is for yourself |

The overview does not show the ids. Find them in the port list, or in the output of the script:

```powershell
(.\New-VcfFirewallOverview.ps1 -WorkbookPath .\pnp.xlsx).Rules | Format-List Source, Destination, Port, RuleIds
```

The update names the corrections of rules that Broadcom changed or removed.

## Rules that Broadcom's list lacks

`additionalRules` holds rules that this project added, with the same fields as `rules` and a `reference` to the source. Their `id` starts with `added-`. An update keeps them.

- SFTP backup of SDDC Manager, NSX Manager, the VCF management services (the fleet components) and VCF Automation. Broadcom has only the rule for vCenter. The address and the port come from the SFTP settings in the workbook.
- Witness traffic from the hosts to the witness. Broadcom's port list has only the other direction, plus ICMP. TCP 2233 and UDP 12321, 12345 and 23451 are Required. TCP 12443 has the status Check.
- BGP (TCP 179) and BFD (UDP 3784) between the NSX Edge nodes and the physical switches, for a domain with an Edge cluster.
- vCenter (902) and SDDC Manager (443 and 902) to the witness. Broadcom has comparable rules for the ESX hosts, but does not name the witness.

Broadcom's list has the vSAN addresses of the hosts in the rules with the witness. With witness traffic separation, the default, `lib\Set-WitnessTraffic.ps1` replaces them with the management addresses when the scripts read the file. With `-SharedWitnessTraffic` the rules have the vSAN addresses. The file keeps Broadcom's own values, so that an update can compare them. A correction of your own still wins.

The other ESX management rules for the vSAN witness are not in the file. The script derives them from Broadcom's rules for ESX hosts, for the endpoints in `$WitnessPeers`.

## Review after an update

Search the port list for `Review:`. Check the `condition` of the rule and, for a new endpoint, its `type` and `addressKeys`. Then remove the note, and for an endpoint also `verify`. As long as the note is there, the overview gives the rule the status Check. An update keeps your changes to these fields.

## Rule

| Field | Meaning |
|---|---|
| `product`, `releases` | Product and releases the rule is published under |
| `source`, `destination` | Names that refer to an entry in `endpoints` |
| `ports` | List of ports or ranges. `any` = all ports; `type 8 code 0` = ICMP. Empty when Broadcom gives no number: see `note` |
| `protocols` | `TCP`, `UDP`, `ICMP` or `ESP` |
| `application` | Broadcom's own value when it named an application protocol such as HTTPS; `protocols` is then set to TCP |
| `scope` | `network` = can cross a firewall; `cluster` = inside a cluster; `loopback` = inside one appliance. Use `network` for a firewall request |
| `condition` | See below |
| `sourceAddressKeys`, `destinationAddressKeys` | Override the keys of the endpoint for this rule |
| `note` | Ambiguity or suspected error in the source |

## Condition

A rule applies when all of these hold:

- `allProducts`: every product is deployed, according to the visible sheets of the workbook or `-IncludeProduct`
- `anyProducts`: at least one product is deployed
- `flags`: every key is `true`
- `when`: a feature the workbook has no switch for, in words. Someone has to decide this

`workbook.productKeys` lists all product keys. `ownRules` is 0 for products without rules of their own.

## Endpoint

| `type` | Meaning |
|---|---|
| `workbook` | Address is in the workbook: `addressKeys` (keys that the script links to input cells, per `mgmt`, `wld` or `shared`) or `workbookNames` (cell names in the workbook) |
| `manual` | Part of VCF, but the address is not mapped to the workbook |
| `external` | Outside VCF, such as Active Directory, management workstations or an internet address |
| `cluster`, `loopback` | Internal, no address needed |

`verify` is `true` when the mapping or the address needs a check by hand; `note` says why. Endpoint names differ by more than upper and lower case, because PowerShell cannot read the file otherwise.

## Good to know

- The same source, destination and port can occur under several products or releases. Merge them in the overview.
- `condition_active_directory` is true when the cell `flt_vidb_identity_provider_chosen` is `AD/LDAP`.
- For a stretched cluster, the script adds the addresses of the second availability zone. The keys have only the first.
