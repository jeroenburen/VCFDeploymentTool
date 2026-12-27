# Firewall rules for VCF 9.1

`vcf-9.1-firewall-rules.json` holds the network ports for VCF 9.1: source, destination, port, protocol and the condition under which a rule applies. It is the data behind `New-VcfFirewallOverview.ps1`. It contains no addresses of an environment, only the names of the workbook keys that hold them.

The ports come from [VMware Ports and Protocols](https://ports.broadcom.com/) for VCF 9.1 (exact product selection in `source.url`, retrieved 2026-12-27). Each rule keeps the Broadcom `id`. Broadcom's service descriptions are not copied. The conditions and the mapping to the workbook are our own interpretation, not Broadcom's.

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

- `allProducts`: every key is `Included` on the workbook sheet 'VCF ACL Summary'
- `anyProducts`: at least one key is `Included`
- `flags`: every key is `true`
- `when`: a feature the workbook has no switch for, in words. Someone has to decide this

`workbook.productKeys` lists all product keys with their cell. `ownRules` is 0 for products without rules of their own.

## Endpoint

| `type` | Meaning |
|---|---|
| `workbook` | Address is in the workbook: `addressKeys` (keys on 'VCF ACL Summary', per `mgmt`, `wld` or `shared`) or `workbookNames` (named ranges elsewhere in the workbook) |
| `manual` | Part of VCF, but the address is not mapped to the workbook |
| `external` | Outside VCF, such as Active Directory, management workstations or an internet address |
| `cluster`, `loopback` | Internal, no address needed |

`verify` is `true` when the mapping or the address needs a check by hand; `note` says why. Endpoint names differ by more than upper and lower case, because PowerShell cannot read the file otherwise.

## Good to know

- The same source, destination and port can occur under several products or releases. Merge them in the overview.
- The cell for `condition_active_directory` (B43) is always `false`, because its formula searches for text that the drop-down does not offer. Test the named range `flt_vidb_identity_provider_chosen` for `AD/LDAP` instead.
- For a stretched cluster, the ACL sheet has no addresses of the second availability zone.
