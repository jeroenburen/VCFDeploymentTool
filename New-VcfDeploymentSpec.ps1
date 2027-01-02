<#
.SYNOPSIS
    Builds VCF 9.1 JSON specifications from a Planning and Preparation Workbook.

.DESCRIPTION
    Reads a VMware Cloud Foundation 9.1.x Planning and Preparation Workbook (.xlsx) and generates:

      1. A VCF Installer JSON specification for the deployment option chosen in the workbook
         ('VCF & VVF Planning', Operation to be performed):
           - Deploy a new VCF fleet                         -> workflowType VCF
           - Deploy a VCF Instance in an existing VCF fleet -> workflowType VCF_EXTEND
           - Deploy deferred components                     -> workflowType VCF_COMPLETE
      2. An SDDC Manager clusterStretchSpec for the management domain cluster, when
         vSAN Stretched Cluster on 'Configure Management Domain' is "Include".

    Optionally it connects to:
      - SDDC Manager, to look up the cluster ID, the AZ2 host IDs, the AZ1 switch layout and NSX uplink
        names, and to check that the AZ2 hosts are commissioned and unassigned. (These IDs live in
        SDDC Manager, not in vCenter.)
      - The management domain vCenter, to check that the cluster, the dedicated port group and the
        vSAN witness host exist.
      - Each ESX host, SDDC Manager, vCenter and VCF Operations on TCP 443, to read SSL thumbprints.
      - The VCF Installer and SDDC Manager validation APIs, to validate the generated specs.

    It never starts a deployment and never stretches a cluster. Every value it cannot find is written
    into the JSON as "MISSING: <what> (<sheet>!<cell>)" and listed in the report, so nothing is
    silently guessed.

    Inputs are read by their cell name (defined name in Excel), and by section and label where a cell has no
    name, so moved rows and columns do not matter. The report lists cell names that are not in the workbook.

    The workbook is read directly from the .xlsx file (cached cell values). Excel and the
    ImportExcel module are not needed. Works in Windows PowerShell 5.1 and PowerShell 7.

.PARAMETER Task
    What to do:
      Installer   the VCF Installer spec
      Commission  commission the AZ2 hosts in SDDC Manager (creates the network pool first if needed)
      Stretch     the stretch spec for the management cluster
      All         all three, in that order
    Without -Task the script does what version 1.0 did: the installer spec, plus the stretch spec when
    vSAN Stretched Cluster on 'Configure Management Domain' is "Include".

.PARAMETER Commit
    Only for -Task Commission or All. Without -Commit the script builds the commissioning JSON and validates
    it on SDDC Manager, but changes nothing. With -Commit it creates the network pool if it does not exist and
    commissions the hosts after a successful validation. You are asked to confirm each change;
    -Confirm:$false skips that, -WhatIf shows what would happen.

.PARAMETER Menu
    Guided start: asks for the workbook, the task and the options, shows the equivalent command line and
    runs it. With -Task it does not ask for the task.

.PARAMETER EsxCredential
    Root credential for the hosts to commission. Default: the user name and password under Commission Hosts on
    'Configure Management Domain', or a prompt.

.PARAMETER WorkbookPath
    Path to the Planning and Preparation Workbook (.xlsx). Without it, the help is shown.

.PARAMETER Help
    Shows this help. Same as running the script without parameters, or with -?. See also -Menu.

.PARAMETER OutputFolder
    Base folder for the output. Default: .\vcf-specs
    Every run writes its JSON files and report to a new subfolder, <sddcId>-<yyyyMMdd-HHmmss>, so earlier
    runs are kept. The JSON files can contain plain-text passwords: delete run folders you no longer need.

.PARAMETER Overwrite
    Write directly to -OutputFolder, without a subfolder per run. Files with the same name from an earlier
    run are overwritten. Use it for automation that expects the files in a fixed location.

.PARAMETER DeploymentOption
    Overrides the deployment option in the workbook: NewFleet, NewInstance or DeferredComponents.

.PARAMETER Stretch
    Auto (default) follows vSAN Stretched Cluster on 'Configure Management Domain'. Include or Exclude override it.

.PARAMETER SharedWitnessTraffic
    For a stretched cluster without witness traffic separation: the ESX hosts talk to the vSAN witness from their vSAN
    addresses. By default they use their management address (vmk0), as in the VCF design. Sets witnessTrafficSharedWithVsanTraffic
    in the stretch spec to true. Use the same choice for New-VcfFirewallOverview.ps1.

.PARAMETER Credential
    SSO administrator (for example administrator@vsphere.local) for SDDC Manager and vCenter.
    You are prompted when a live lookup needs it.

.PARAMETER SddcManagerFqdn
    SDDC Manager FQDN. Default: the value in the workbook.

.PARAMETER VCenterFqdn
    Management domain vCenter FQDN. Default: the value in the workbook.

.PARAMETER Offline
    Skip every network connection (no DNS, thumbprint, SDDC Manager or vCenter lookups).

.PARAMETER SkipCertificateCheck
    Accept untrusted certificates on SDDC Manager, vCenter and the VCF Installer.

.PARAMETER ValidateStretchSpec
    Send the generated stretch spec to POST /v1/clusters/{id}/validations on SDDC Manager and wait
    for the result. This only validates; it does not stretch the cluster.

.PARAMETER InstallerFqdn
    VCF Installer appliance FQDN. When given together with -ValidateInstallerSpec, the installer
    spec is validated with POST /v1/sddcs/validations. This only validates; it does not deploy.

.PARAMETER InstallerCredential
    VCF Installer credential (admin@local, or administrator@vsphere.local when the installer has
    switched to SDDC Manager mode).

.PARAMETER ValidateInstallerSpec
    Validate the installer spec on the VCF Installer (needs -InstallerFqdn).

.PARAMETER OverlayTransportZoneName
    Name of the NSX overlay transport zone in the installer spec. Default: overlay-tz-mgmt-nsxt, the name the
    VCF Installer uses for the management domain. Use it for a name agreed with the customer.

.PARAMETER VcfManagementNetworkAs
    How a dedicated "VCF management network" (new fleet / new instance) is written:
      NetworkSpec (default): a networkSpecs entry with networkType FLEET_MANAGEMENT
      XRegion: vcfManagementComponentsInfrastructureSpec.xRegionNetwork (port group must exist)
      Both
    FLEET_MANAGEMENT is in the 9.1.1 API schema but not in Broadcom's published examples.

.PARAMETER RedactPasswords
    Also write copies of the JSON files with every password replaced by "<REDACTED>".

.PARAMETER UseSampleValues
    Fill empty "Your Value" cells with the workbook's sample values. For testing only.

.EXAMPLE
    .\New-VcfDeploymentSpec.ps1 -Help

    Shows this help (also: no parameters, -h or -?). Use Get-Help .\New-VcfDeploymentSpec.ps1 -Full for every parameter.

.EXAMPLE
    .\New-VcfDeploymentSpec.ps1 -Menu

    Guided start: answers a few questions and shows the command line for next time.

.EXAMPLE
    .\New-VcfDeploymentSpec.ps1 -WorkbookPath .\pnp.xlsx -Task Commission -Credential (Get-Credential administrator@vsphere.local)

    Builds the commissioning JSON for the AZ2 hosts, reads their thumbprints, looks up the network pool and
    validates the hosts on SDDC Manager. Nothing is changed.

.EXAMPLE
    .\New-VcfDeploymentSpec.ps1 -WorkbookPath .\pnp.xlsx -Task Commission -Commit

    Same, then creates the network pool if needed and commissions the hosts. Asks for confirmation first.

.EXAMPLE
    .\New-VcfDeploymentSpec.ps1 -WorkbookPath .\pnp.xlsx -Offline

    Builds the JSON files from the workbook only and reports what is missing.

.EXAMPLE
    $cred = Get-Credential administrator@vsphere.local
    .\New-VcfDeploymentSpec.ps1 -WorkbookPath .\pnp.xlsx -Credential $cred -ValidateStretchSpec

    After bring-up and host commissioning: fills the stretch spec with the IDs from SDDC Manager,
    checks prerequisites and validates the stretch spec on SDDC Manager.

.EXAMPLE
    .\New-VcfDeploymentSpec.ps1 -WorkbookPath .\pnp.xlsx -InstallerFqdn sfo-vcf01.sfo.rainpole.io `
        -InstallerCredential (Get-Credential admin@local) -ValidateInstallerSpec

    Before bring-up: reads the ESX thumbprints, checks DNS and validates the installer spec.

.NOTES
    Version 1.6 - VCF 9.1.1 / 9.1.2 Planning and Preparation Workbook.

    Change history:
      1.6    -Menu with -Task skips the question for the task.
      1.5    -SharedWitnessTraffic: stretch spec without witness traffic separation. -Menu asks for it.
      1.4.1  JSON files indented with 4 spaces per level, the same on Windows PowerShell 5.1 and PowerShell 7.
      1.4    Hidden sheets are not read. Cells that are found neither by name nor by label are reported, also optional ones.
      1.3    The workbook is read by cell name, and by section and label for cells without a name, instead of by
             fixed rows and columns. Cell names that are not in the workbook are reported.
      1.2.2  -Menu: Tab completes the workbook and the output folder (with lib\Read-Path.ps1); a path in quotes works.
      1.2.1  Stretch spec: host IDs from the workbook are matched by host number, so an empty row between the AZ2
             hosts no longer shifts them. The TEP range check also looks at the end address.
             Script renamed from New-VcfSpecsFromWorkbook.ps1 to New-VcfDeploymentSpec.ps1.
      1.2    Every run writes to its own subfolder, <OutputFolder>\<sddcId>-<yyyyMMdd-HHmmss>, instead of
             overwriting the previous files. -Overwrite writes directly to -OutputFolder as before; -Menu asks
             for it. Reminder when older run folders, which can contain plain-text passwords, are still there.
      1.1.3  Only the overlay transport zone on the NSX switch (no VLAN transport zone), named
             overlay-tz-mgmt-nsxt or -OverlayTransportZoneName; -Menu asks for the name.
      1.1.2  Installer spec closer to what the VCF Installer saves after a deployment: nsxtManagerSize (L328),
             vcenterSpec.vmSize (L40, or L325 with customized sizing) and storageSize (L326) always written;
             fleetLcmSpec / sddcLcmSpec hostnames (fleet / instance components FQDN) and empty fleetDepotSpec,
             telemetryAcceptorSpec, saltSpec and saltRaasSpec added; skipNsxOverlayOverManagementNetwork removed
             (it only applies when converting an existing vCenter).
      1.1.1  vspClusterSpec.name = <sddcId>-vmsp-01, as in the spec the VCF Installer saves after a deployment.
      1.1    -Task (Installer, Commission, Stretch, All); host commissioning and network pool creation with
             -Commit and a confirmation prompt; -Menu for a guided start.
      1.0.3  MISSING results shown in orange (DarkYellow where the console has no ANSI colours).
      1.0.2  JSON written with plain ' < > & on Windows PowerShell 5.1 (no \u0027 escapes).
      1.0.1  Help shown when run without parameters, or with -Help, -h or -?.
      1.0    First version.
    Schemas: VCF Installer API 9.1.1 (SddcSpec) and SDDC Manager API 9.1.1 (ClusterStretchSpec,
    HostCommissionSpec, NetworkPool).
#>
[CmdletBinding(SupportsShouldProcess, ConfirmImpact = 'High')]
param(
    [string]$WorkbookPath,
    [ValidateSet('Installer', 'Commission', 'Stretch', 'All')][string]$Task,
    [switch]$Commit,
    [switch]$Menu,
    [pscredential]$EsxCredential,
    [Alias('h')][switch]$Help,
    [string]$OutputFolder = (Join-Path (Get-Location) 'vcf-specs'),
    [switch]$Overwrite,
    [ValidateSet('NewFleet', 'NewInstance', 'DeferredComponents')][string]$DeploymentOption,
    [ValidateSet('Auto', 'Include', 'Exclude')][string]$Stretch = 'Auto',
    [switch]$SharedWitnessTraffic,
    [pscredential]$Credential,
    [string]$SddcManagerFqdn,
    [string]$VCenterFqdn,
    [switch]$Offline,
    [switch]$SkipCertificateCheck,
    [switch]$ValidateStretchSpec,
    [string]$InstallerFqdn,
    [pscredential]$InstallerCredential,
    [switch]$ValidateInstallerSpec,
    [ValidateSet('NetworkSpec', 'XRegion', 'Both')][string]$VcfManagementNetworkAs = 'NetworkSpec',
    [string]$OverlayTransportZoneName,
    [switch]$RedactPasswords,
    [switch]$UseSampleValues,
    [int]$SampleHostCount = 4,
    [int]$TimeoutSeconds = 10
)

$ScriptVersion = '1.6'
$Script:Cmdlet = $PSCmdlet

function Show-VcfMenu {
    # Asks the questions, shows the equivalent command line, then runs the script with those parameters.
    $ask = { param($q, $def) $a = Read-Host $(if ($def) { "$q [$def]" } else { $q }); if ([string]::IsNullOrWhiteSpace($a)) { $def } else { $a.Trim() } }
    # Completion with Tab comes from a separate file. Without it, for example when only this script is copied, the menu still works.
    $pathReader = Join-Path (Join-Path $PSScriptRoot 'lib') 'Read-Path.ps1'
    if (Test-Path -LiteralPath $pathReader) { . $pathReader; $askPath = { param($q, $def, $ext) Read-Path $q $def $ext } }
    else { $askPath = { param($q, $def) "$(& $ask $q $def)".Trim('"', "'") } }
    $yes = { param($q, $def) $a = Read-Host ('{0} ({1})' -f $q, $(if ($def) { 'Y/n' } else { 'y/N' })); if ([string]::IsNullOrWhiteSpace($a)) { [bool]$def } else { $a.Trim() -match '^(y|yes|j|ja)$' } }
    Write-Host ''
    Write-Host "VCF spec builder $ScriptVersion - guided start" -ForegroundColor Cyan
    Write-Host 'Press Enter to accept the value in brackets. Press Tab to complete a path.' -ForegroundColor DarkGray
    $defWb = Get-ChildItem -Path . -Filter '*.xlsx' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    $wb = $null
    while (-not $wb) {
        $wb = & $askPath 'Workbook (.xlsx)' $(if ($defWb) { $defWb.Name } else { '' }) '.xlsx'
        if (-not $wb -or -not (Test-Path -LiteralPath $wb)) { Write-Host "  Not found: $wb" -ForegroundColor Red; $wb = $null }
    }
    $t = $Task
    if (-not $t) {
        Write-Host ''
        Write-Host 'What do you want to do?'
        Write-Host '  1) Installer spec   - JSON for the VCF Installer (bring-up)'
        Write-Host '  2) Commission hosts - the AZ2 hosts in SDDC Manager'
        Write-Host '  3) Stretch spec     - stretch the management cluster'
        Write-Host '  4) All of the above'
        $c = ''; while ($c -notmatch '^[1-4]$') { $c = & $ask 'Choice' '1' }
        $t = @{ '1' = 'Installer'; '2' = 'Commission'; '3' = 'Stretch'; '4' = 'All' }[$c]
    }
    $p = [ordered]@{ WorkbookPath = $wb; Task = $t }
    if (-not (& $yes 'Connect to the environment for lookups and checks?' $true)) { $p.Offline = $true }
    else {
        if ($t -ne 'Installer') {
            $s = & $ask 'SDDC Manager FQDN (Enter = from the workbook)' ''; if ($s) { $p.SddcManagerFqdn = $s }
            $v = & $ask 'vCenter FQDN (Enter = from the workbook)' ''; if ($v) { $p.VCenterFqdn = $v }
        }
        if (& $yes 'Accept untrusted (self-signed) certificates?' $false) { $p.SkipCertificateCheck = $true }
        if ($t -in 'Installer', 'All' -and (& $yes 'Validate the installer spec on the VCF Installer?' $false)) {
            $i = ''; while (-not $i) { $i = & $ask 'VCF Installer FQDN' '' }; $p.InstallerFqdn = $i; $p.ValidateInstallerSpec = $true
        }
        if ($t -in 'Stretch', 'All' -and (& $yes 'Validate the stretch spec on SDDC Manager?' $true)) { $p.ValidateStretchSpec = $true }
        if ($t -in 'Commission', 'All' -and (& $yes 'Commission the hosts after a successful validation? You confirm again before anything changes' $false)) { $p.Commit = $true }
    }
    if ($t -in 'Installer', 'All') {
        $tz = & $ask 'Overlay transport zone name' 'overlay-tz-mgmt-nsxt'
        if ($tz -ne 'overlay-tz-mgmt-nsxt') { $p.OverlayTransportZoneName = $tz }
    }
    if ($t -in 'Stretch', 'All' -and -not (& $yes 'Witness traffic separation: do the hosts reach the vSAN witness from their management address (vmk0)? No = from their vSAN address' $true)) {
        $p.SharedWitnessTraffic = $true
        Write-Host '  Make the same choice for the firewall overview.' -ForegroundColor Yellow
    }
    $out = & $askPath 'Output folder' '.\vcf-specs'; if ($out -ne '.\vcf-specs') { $p.OutputFolder = $out }
    if (& $yes 'Overwrite the files of an earlier run? No = a new subfolder for every run' $false) { $p.Overwrite = $true }
    if (& $yes 'Also write copies without passwords?' $false) { $p.RedactPasswords = $true }
    $cmd = '.\' + (Split-Path $PSCommandPath -Leaf)
    foreach ($k in $p.Keys) { if ($p[$k] -is [bool]) { $cmd += " -$k" } else { $cmd += " -$k '" + ("$($p[$k])" -replace "'", "''") + "'" } }
    Write-Host ''
    Write-Host 'Command line for next time:' -ForegroundColor Cyan
    Write-Host "  $cmd"
    Write-Host ''
    if (-not (& $yes 'Run it now?' $true)) { return }
    $splat = @{}
    foreach ($k in $p.Keys) { if ($p[$k] -is [bool]) { $splat[$k] = [switch]$p[$k] } else { $splat[$k] = $p[$k] } }
    & $PSCommandPath @splat
}

if ($Menu) { Show-VcfMenu; return }
if ($Help -or -not $WorkbookPath) {
    Get-Help -Name $PSCommandPath -Detailed | Out-String -Width 120 | Out-Host
    Write-Host "Tip: run '$($MyInvocation.MyCommand.Name) -Menu' for a guided start." -ForegroundColor Cyan
    if (-not $Help -and $PSBoundParameters.Count -gt 0) { Write-Host 'Missing parameter: -WorkbookPath' -ForegroundColor Yellow }
    return
}
if ($Commit -and $Task -notin 'Commission', 'All') { Write-Host '-Commit only applies to -Task Commission or -Task All.' -ForegroundColor Red; return }
if (-not (Test-Path -LiteralPath $WorkbookPath)) { Write-Host "Workbook not found: $WorkbookPath" -ForegroundColor Red; Write-Host "Run '$($MyInvocation.MyCommand.Name) -Help' for usage."; return }

Set-StrictMode -Version 1.0
$ErrorActionPreference = 'Stop'

#region ---------- Results and output helpers ----------
# Orange needs ANSI colours (PowerShell 7, Windows Terminal, VS Code). Elsewhere MISSING falls back to DarkYellow.
$Script:Ansi = $false
try { $Script:Ansi = [bool]$Host.UI.SupportsVirtualTerminal -and -not [Console]::IsOutputRedirected -and -not $env:NO_COLOR } catch { }
$Script:Results = New-Object System.Collections.Generic.List[object]
$Script:Missing = New-Object System.Collections.Generic.List[object]
$Script:SampleCount = 0
$Script:ValueCount = 0

function Add-Result {
    param([string]$Area, [string]$Check, [ValidateSet('PASS', 'WARN', 'FAIL', 'INFO', 'MISSING', 'SKIP')][string]$Status, [string]$Detail = '')
    $Script:Results.Add([pscustomobject]@{ Area = $Area; Check = $Check; Status = $Status; Detail = $Detail })
    $color = @{ PASS = 'Green'; WARN = 'Yellow'; FAIL = 'Red'; INFO = 'Gray'; MISSING = 'DarkYellow'; SKIP = 'DarkGray' }[$Status]
    $line = '  [{0,-7}] {1}: {2}' -f $Status, $Area, $Check
    if ($Detail) { $line += " - $Detail" }
    if ($Status -eq 'MISSING' -and $Script:Ansi) { Write-Host ("$([char]27)[38;5;208m{0}$([char]27)[0m" -f $line); return }
    Write-Host $line -ForegroundColor $color
}
function Write-Step([string]$Text) { Write-Host ''; Write-Host "== $Text" -ForegroundColor Cyan }
function Test-Missing($Value) { return ($Value -is [string]) -and $Value.StartsWith('MISSING:') }
#endregion

#region ---------- IP helpers ----------
function ConvertTo-IPNumber([string]$Ip) {
    if ($null -eq $Ip) { return $null }
    $m = [regex]::Match($Ip.Trim(), '^(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})$')
    if (-not $m.Success) { return $null }
    $n = [uint64]0
    for ($i = 1; $i -le 4; $i++) { $o = [int]$m.Groups[$i].Value; if ($o -gt 255) { return $null }; $n = $n * 256 + $o }
    return $n
}
function ConvertFrom-IPNumber([uint64]$N) { return '{0}.{1}.{2}.{3}' -f (($N -shr 24) -band 255), (($N -shr 16) -band 255), (($N -shr 8) -band 255), ($N -band 255) }
function Get-CidrInfo([string]$Cidr) {
    if (-not $Cidr) { return $null }
    $m = [regex]::Match($Cidr.Trim(), '^(.+)/(\d{1,2})$')
    if (-not $m.Success -or [int]$m.Groups[2].Value -gt 32) { return $null }
    $ip = ConvertTo-IPNumber $m.Groups[1].Value; if ($null -eq $ip) { return $null }
    $bits = [int]$m.Groups[2].Value
    $mask = if ($bits -eq 0) { [uint64]0 } else { ([uint64]4294967295 -shl (32 - $bits)) -band [uint64]4294967295 }
    $net = $ip -band $mask
    return [pscustomobject]@{ Ip = $ip; Net = $net; Mask = $mask; Bits = $bits
        Gateway = ConvertFrom-IPNumber $ip; Subnet = ('{0}/{1}' -f (ConvertFrom-IPNumber $net), $bits); MaskText = ConvertFrom-IPNumber $mask 
    }
}
function Test-InCidr([string]$Ip, $Info) { $n = ConvertTo-IPNumber $Ip; return ($null -ne $Info) -and ($null -ne $n) -and (($n -band $Info.Mask) -eq $Info.Net) }
function Get-RangeSize([string]$From, [string]$To) { $a = ConvertTo-IPNumber $From; $b = ConvertTo-IPNumber $To; if ($null -eq $a -or $null -eq $b -or $b -lt $a) { return 0 }; return [int]($b - $a + 1) }
function Expand-IPRange([string]$From, [string]$To) {
    $a = ConvertTo-IPNumber $From; $b = ConvertTo-IPNumber $To
    if ($null -eq $a -or $null -eq $b -or $b -lt $a -or ($b - $a) -gt 255) { return @() }
    $list = @(); for ($i = $a; $i -le $b; $i++) { $list += ConvertFrom-IPNumber $i }; return , $list
}
function ConvertTo-PrefixLength([string]$Mask) { $n = ConvertTo-IPNumber $Mask; if ($null -eq $n) { return $null }; $b = [Convert]::ToString([int64]$n, 2).TrimEnd('0'); return $b.Length }
function Test-Fqdn([string]$Name) { return ($Name -and $Name -match '^(?=.{1,253}$)([a-zA-Z0-9]([a-zA-Z0-9-]{0,61}[a-zA-Z0-9])?\.)+[a-zA-Z]{2,}$') }
#endregion

#region ---------- XLSX reader (no Excel needed) ----------
function Read-XlsxSheets {
    param([string]$Path, [string[]]$SheetNames)
    Add-Type -AssemblyName System.IO.Compression, System.IO.Compression.FileSystem
    $full = (Resolve-Path -LiteralPath $Path).ProviderPath
    $zip = [System.IO.Compression.ZipFile]::OpenRead($full)
    try {
        $readXml = {
            param($entryName)
            $e = $zip.GetEntry($entryName); if (-not $e) { return $null }
            $sr = New-Object System.IO.StreamReader($e.Open())
            try { $x = New-Object System.Xml.XmlDocument; $x.PreserveWhitespace = $true; $x.LoadXml($sr.ReadToEnd()); return $x } finally { $sr.Dispose() }
        }
        $nsUri = 'http://schemas.openxmlformats.org/spreadsheetml/2006/main'
        $wbXml = & $readXml 'xl/workbook.xml'
        $relXml = & $readXml 'xl/_rels/workbook.xml.rels'
        if (-not $wbXml) { throw "'$Path' is not an .xlsx workbook." }
        $ns = New-Object System.Xml.XmlNamespaceManager($wbXml.NameTable); $ns.AddNamespace('x', $nsUri)
        $ns.AddNamespace('r', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
        $targets = @{}
        foreach ($rel in $relXml.DocumentElement.ChildNodes) { if ($rel.Attributes) { $targets[$rel.GetAttribute('Id')] = $rel.GetAttribute('Target') } }
        $sheetFiles = @{}
        foreach ($s in $wbXml.SelectNodes('//x:sheets/x:sheet', $ns)) {
            if ($s.GetAttribute('state') -in 'hidden', 'veryHidden') { continue }   # hidden sheets are never read
            $rid = $s.GetAttribute('id', 'http://schemas.openxmlformats.org/officeDocument/2006/relationships')
            $t = $targets[$rid]; if ($t) { $t = $t.TrimStart('/'); if (-not $t.StartsWith('xl/')) { $t = 'xl/' + $t }; $sheetFiles[$s.GetAttribute('name')] = $t }
        }
        $shared = New-Object System.Collections.Generic.List[string]
        # Cell names (defined names) of single cells: name -> sheet and cell. Names of ranges, formulas and deleted cells (#REF!) are left out.
        if (-not $Script:Names) {
            $Script:Names = @{}
            foreach ($d in $wbXml.SelectNodes('//x:definedNames/x:definedName', $ns)) {
                if ($d.InnerText -match "^'?([^\[\]]+?)'?!\`$?([A-Z]+)\`$?(\d+)$" -and -not $d.HasAttribute('localSheetId')) {
                    $cell = [pscustomobject]@{ Sheet = $Matches[1] -replace "''", "'"; Column = $Matches[2]; Row = [int]$Matches[3] }
                    if ($sheetFiles.ContainsKey($cell.Sheet)) { $Script:Names[$d.GetAttribute('name')] = $cell }
                }
            }
        }
        $ssXml = & $readXml 'xl/sharedStrings.xml'
        if ($ssXml) {
            $ns2 = New-Object System.Xml.XmlNamespaceManager($ssXml.NameTable); $ns2.AddNamespace('x', $nsUri)
            foreach ($si in $ssXml.SelectNodes('//x:si', $ns2)) {
                $sb = New-Object System.Text.StringBuilder
                foreach ($t in $si.SelectNodes('./x:t | ./x:r/x:t', $ns2)) { [void]$sb.Append($t.InnerText) }
                $shared.Add($sb.ToString())
            }
        }
        $result = @{}
        foreach ($name in $SheetNames) {
            if (-not $sheetFiles.ContainsKey($name)) { continue }
            $sx = & $readXml $sheetFiles[$name]
            $ns3 = New-Object System.Xml.XmlNamespaceManager($sx.NameTable); $ns3.AddNamespace('x', $nsUri)
            $cells = @{}
            foreach ($c in $sx.SelectNodes('//x:sheetData/x:row/x:c', $ns3)) {
                $ref = $c.GetAttribute('r'); $type = $c.GetAttribute('t')
                $vNode = $c.SelectSingleNode('./x:v', $ns3)
                $val = $null
                switch ($type) {
                    's' { if ($vNode) { $val = $shared[[int]$vNode.InnerText] } }
                    'inlineStr' { $is = $c.SelectSingleNode('./x:is', $ns3); if ($is) { $val = $is.InnerText } }
                    'b' { if ($vNode) { $val = if ($vNode.InnerText -eq '1') { 'TRUE' } else { 'FALSE' } } }
                    'e' { $val = $null }
                    default { if ($vNode) { $val = $vNode.InnerText } }
                }
                if ($null -ne $val) {
                    $val = $val.Trim()
                    if ($val -match '^-?\d+\.\d{6,}$') { $val = ([double]::Parse($val, [Globalization.CultureInfo]::InvariantCulture)).ToString([Globalization.CultureInfo]::InvariantCulture) }
                    $cells[$ref] = $val
                }
            }
            $result[$name] = $cells
        }
        return $result
    }
    finally { $zip.Dispose() }
}

function Get-NextColumn([string]$Column, [int]$Offset) {
    # Get-NextColumn L -1 -> K. $null when there is no such column.
    $n = 0; foreach ($ch in $Column.ToCharArray()) { $n = $n * 26 + [int]$ch - 64 }
    $n += $Offset; if ($n -lt 1) { return $null }
    $name = ''; while ($n -gt 0) { $n--; $name = [string][char](65 + $n % 26) + $name; $n = [int][Math]::Floor($n / 26) }
    return $name
}
function Get-ValueColumn([hashtable]$Cells) {
    # The column with the header "Your Value". The sample stands left of it, the label left of the sample and the notes right of it.
    if (-not $Cells) { return $null }
    $top = $Cells.Keys | Where-Object { $Cells[$_] -eq 'Your Value' } | Group-Object { $_ -replace '\d', '' } | Sort-Object Count -Descending | Select-Object -First 1
    if ($top) { return $top.Name }
    return $null
}
function Get-CleanValue($Value) { if ($null -eq $Value -or $Value -match '^(Value Missing|n/a)$') { return '' }; return $Value }

function New-SheetRow([string]$Sheet, [string]$ValueCol, [int]$Row, [string]$Section, [string]$SampleRef) {
    # One input: the value cell with its label, sample and note.
    $cells = $Script:Cells[$Sheet]
    $at = { param($offset) $c = Get-NextColumn $ValueCol $offset; if ($c) { $cells["$c$Row"] } }
    $label = Get-CleanValue (& $at -2)
    $sample = if ($SampleRef) { $cells[$SampleRef] } else { & $at -1 }
    $note = @((& $at 1), (& $at 2) | Where-Object { $_ }) -join ' '
    return [pscustomobject]@{ Sheet = $Sheet; Row = $Row; Label = $label; Sample = (Get-CleanValue $sample); Value = (Get-CleanValue $cells["$ValueCol$Row"]); Note = $note; Section = $Section; Cell = "$ValueCol$Row"; NLabel = (Get-Norm $label); NSection = (Get-Norm $Section) }
}
function Get-SheetRows([string]$Sheet) {
    # Turns a sheet into rows of Label / Sample / Value / Note, with the current section header.
    $rows = New-Object System.Collections.Generic.List[object]
    $valueCol = $Script:ValueColumns[$Sheet]
    if (-not $valueCol) { return $rows }
    $section = ''
    foreach ($r in @($Script:Cells[$Sheet].Keys | ForEach-Object { [int]($_ -replace '^[A-Z]+', '') } | Sort-Object -Unique)) {
        $row = New-SheetRow $Sheet $valueCol $r $section
        if (-not $row.Label -and -not $row.Sample -and -not $row.Value) { continue }
        if ($row.Label -match '^(Configuration|Name)$') { continue }
        if ($row.Label -and -not $row.Sample -and -not $row.Value) { if ($row.Label.Length -le 45) { $section = $row.Label }; continue }
        $rows.Add($row)
    }
    return $rows
}
#endregion

#region ---------- Workbook queries ----------
function Get-Norm([string]$s) { if ($null -eq $s) { return '' }; return (($s.ToLowerInvariant() -replace '\s+', ' ') -replace '[^a-z0-9#: ]', '').Trim() }

# Every input is read by its cell name (defined name in Excel), so rows and columns can move in a new workbook version.
# The section and label are used for the cells without a name, and for a name that is not in the workbook.
function Get-NamedRow([string]$Name) {
    $n = $Script:Names[$Name]; if (-not $n) { return $null }
    if (-not $Script:Cells.ContainsKey($n.Sheet)) {
        # An input that moved to another sheet
        $more = Read-XlsxSheets -Path $WorkbookPath -SheetNames $n.Sheet
        if (-not $more.ContainsKey($n.Sheet)) { return $null }
        $Script:Cells[$n.Sheet] = $more[$n.Sheet]
    }
    $sample = $Script:Names['sample_' + ($Name -replace '^input_', '')]
    $sampleRef = if ($sample -and $sample.Sheet -eq $n.Sheet) { "$($sample.Column)$($sample.Row)" } else { '' }
    return New-SheetRow $n.Sheet $n.Column $n.Row '' $sampleRef
}
function Add-LabelFallback([string]$Name, $Row, [string]$What) {
    # For the report: the cell that was found by its label instead of its name, or a cell that is not in the workbook at all.
    if ($Row) { if ($Name) { $Script:ByLabel[$Name] = "'$($Row.Sheet)'!$($Row.Cell)" } }
    else { $Script:NoCell[$(if ($Name) { $Name } else { $What })] = $What }
}

function Find-WbRow {
    param([string]$Sheet, [string]$Section, [string]$Label, [string]$Name, [int]$From = 0, [int]$To = [int]::MaxValue)
    if ($Name) { $row = Get-NamedRow $Name; if ($row) { return $row } }
    $row = Find-LabelRow -Sheet $Sheet -Section $Section -Label $Label -From $From -To $To
    Add-LabelFallback $Name $row "'$Sheet' $((@($Section, $Label) | Where-Object { $_ }) -join ' / ')"
    return $row
}
function Find-LabelRow {
    param([string]$Sheet, [string]$Section, [string]$Label, [int]$From = 0, [int]$To = [int]::MaxValue)
    $rows = $Script:WB[$Sheet]; if (-not $rows) { return $null }
    $ns = Get-Norm $Section; $nl = Get-Norm $Label
    $cand = foreach ($x in $rows) { if ($x.Row -ge $From -and $x.Row -le $To -and $x.NLabel -and ((-not $Section) -or $x.NSection.StartsWith($ns))) { $x } }
    foreach ($x in @($cand)) { if ($x.NSection -eq $ns -and $x.NLabel -eq $nl) { return $x } }
    foreach ($x in @($cand)) { if ($x.NLabel -eq $nl) { return $x } }
    foreach ($x in @($cand)) { if ($x.NLabel.StartsWith($nl)) { return $x } }
    return $null
}
function Find-HeaderRow([string]$Sheet, [string]$Text, [int]$After = 0) {
    # Row number of the first header that starts with this text, or 0.
    $col = Get-NextColumn $Script:ValueColumns[$Sheet] -2; if (-not $col) { return 0 }
    $cells = $Script:Cells[$Sheet]; $nt = Get-Norm $Text
    $found = $cells.Keys | Where-Object { $_ -match "^$col\d+$" -and (Get-Norm $cells[$_]).StartsWith($nt) } | ForEach-Object { [int]($_ -replace '\D', '') } | Where-Object { $_ -gt $After } | Sort-Object | Select-Object -First 1
    if ($found) { return $found }
    return 0
}
function Get-NumberedRows([string]$NameFormat, $LabelRows, [int]$Named = 16) {
    # Rows of hosts 1 to 16, in that order. LabelRows: host number -> row found by its label, for numbers without a cell name.
    # Named: how many of them have a cell name in the 9.1.1 / 9.1.2 workbook.
    foreach ($n in 1..16) {
        $name = $NameFormat -f $n
        $row = Get-NamedRow $name
        if (-not $row) { $row = $LabelRows[$n]; if (-not $row -or $n -le $Named) { Add-LabelFallback $name $row $name } }
        if ($row) { $row | Add-Member -NotePropertyName Number -NotePropertyValue $n -Force -PassThru }
    }
}
function Get-WbPlace([string]$Sheet, [string]$Section, [string]$Label) {
    $row = Find-LabelRow $Sheet $Section $Label
    if ($row) { return "'$Sheet'!$($row.Cell)" }
    return "'$Sheet' $Section / $Label"
}
function Get-RowsPlace($Rows, [string]$Otherwise) {
    # 'Sheet'!L87:L102, for a message about a list of cells.
    $r = @($Rows); if (-not $r) { return $Otherwise }
    return "'{0}'!{1}:{2}" -f $r[0].Sheet, $r[0].Cell, $r[-1].Cell
}
function Get-WbOption([string]$Name, [string]$Sheet, [string]$Feature) {
    # A choice from a "Select Option" table, as value and cell. There the choice stands left of the name of the feature.
    $row = Get-NamedRow $Name
    if ($row) { return [pscustomobject]@{ Value = $row.Value; Where = "'$($row.Sheet)'!$($row.Cell)" } }
    $cells = $Script:Cells[$Sheet]; $nf = Get-Norm $Feature
    if ($cells) {
        foreach ($ref in $cells.Keys) {
            if ((Get-Norm $cells[$ref]) -ne $nf) { continue }
            $col = Get-NextColumn ($ref -replace '\d', '') -1; if (-not $col) { continue }
            $cell = "$col$($ref -replace '\D', '')"
            $Script:ByLabel[$Name] = "'$Sheet'!$cell"
            return [pscustomobject]@{ Value = (Get-CleanValue $cells[$cell]); Where = "'$Sheet'!$cell" }
        }
    }
    Add-LabelFallback $Name $null "'$Sheet' $Feature"
    return [pscustomobject]@{ Value = $null; Where = "cell name $Name, not found" }
}
function Get-RowValue($Row) {
    if (-not $Row) { return $null }
    if ($Row.Value) { $Script:ValueCount++; return $Row.Value }
    if ($UseSampleValues -and $Row.Sample) { $Script:SampleCount++; return $Row.Sample }
    return $null
}
function Get-WbValue {
    # Optional value: returns $null when it is not filled in.
    param([string]$Sheet, [string]$Section, [string]$Label, [string]$Name, [int]$From = 0, [int]$To = [int]::MaxValue)
    return Get-RowValue (Find-WbRow -Sheet $Sheet -Section $Section -Label $Label -Name $Name -From $From -To $To)
}
function Get-WbRequired {
    # Required value: returns the value, or a "MISSING: ..." placeholder that is also reported.
    param([string]$Sheet, [string]$Section, [string]$Label, [string]$Name, [string]$What, [int]$From = 0, [int]$To = [int]::MaxValue)
    $row = Find-WbRow -Sheet $Sheet -Section $Section -Label $Label -Name $Name -From $From -To $To
    $v = Get-RowValue $row
    if ($v) { return $v }
    if (-not $What) { $What = if ($Section) { "$Section / $Label" } else { $Label } }
    $where = if ($row) { "'$($row.Sheet)'!$($row.Cell)" } else { "not found in sheet '$Sheet'" }
    return (New-Missing -What $What -Where $where)
}
function New-Missing([string]$What, [string]$Where) {
    $text = "MISSING: $What ($Where)"
    if (-not ($Script:Missing | Where-Object { $_.What -eq $What })) { $Script:Missing.Add([pscustomobject]@{ What = $What; Where = $Where }) }
    return $text
}
function Test-Selected($v) { return ($v -match '^(selected|true|yes|include)$') }
function ConvertTo-IntOrText($v) { $n = 0; if ($v -and [int]::TryParse("$v", [ref]$n)) { return $n }; return $v }
#endregion

#region ---------- Network helpers (thumbprints, DNS, REST) ----------
function Get-TlsThumbprint {
    param([string]$Target)
    $hostName = $Target; $port = 443
    if ($Target -match '^(.+):(\d+)$') { $hostName = $Matches[1]; $port = [int]$Matches[2] }
    $client = New-Object System.Net.Sockets.TcpClient
    try {
        $task = $client.ConnectAsync($hostName, $port)
        if (-not $task.Wait($TimeoutSeconds * 1000)) { throw "timeout connecting to ${hostName}:$port" }
        $ssl = New-Object System.Net.Security.SslStream($client.GetStream(), $false, ([System.Net.Security.RemoteCertificateValidationCallback] { $true }))
        try {
            $ssl.AuthenticateAsClient($hostName)
            $raw = $ssl.RemoteCertificate.GetRawCertData()
            $sha = [System.Security.Cryptography.SHA256]::Create()
            return (($sha.ComputeHash($raw) | ForEach-Object { $_.ToString('X2') }) -join ':')
        }
        finally { $ssl.Dispose() }
    }
    finally { $client.Dispose() }
}
function Test-DnsRecord {
    param([string]$Fqdn, [string]$ExpectedIp, [string]$Area = 'DNS')
    if (-not $Fqdn -or (Test-Missing $Fqdn)) { return }
    try {
        $ips = @([System.Net.Dns]::GetHostAddresses($Fqdn) | Where-Object { $_.AddressFamily -eq 'InterNetwork' } | ForEach-Object { $_.IPAddressToString })
        if (-not $ips) { Add-Result $Area $Fqdn 'FAIL' 'no IPv4 (A) record'; return }
        $detail = $ips -join ', '
        if ($ExpectedIp -and ($ips -notcontains $ExpectedIp)) { Add-Result $Area $Fqdn 'FAIL' "resolves to $detail, workbook says $ExpectedIp"; return }
        try {
            $rev = [System.Net.Dns]::GetHostEntry($ips[0]).HostName
            if ($rev -and $rev.TrimEnd('.') -ieq $Fqdn) { Add-Result $Area $Fqdn 'PASS' "$detail (forward and reverse)" }
            else { Add-Result $Area $Fqdn 'WARN' "$detail, but reverse lookup returns '$rev'" }
        }
        catch { Add-Result $Area $Fqdn 'WARN' "$detail, but no reverse (PTR) record" }
    }
    catch { Add-Result $Area $Fqdn 'FAIL' 'does not resolve' }
}

if ($SkipCertificateCheck -and $PSVersionTable.PSVersion.Major -lt 6) {
    if (-not ('TrustAllCertsPolicy' -as [type])) {
        Add-Type @'
using System.Net; using System.Security.Cryptography.X509Certificates;
public class TrustAllCertsPolicy : ICertificatePolicy { public bool CheckValidationResult(ServicePoint s, X509Certificate c, WebRequest r, int p) { return true; } }
'@
    }
    [System.Net.ServicePointManager]::CertificatePolicy = New-Object TrustAllCertsPolicy
}
if ($PSVersionTable.PSVersion.Major -lt 6) {
    [System.Net.ServicePointManager]::SecurityProtocol = [System.Net.SecurityProtocolType]::Tls12
    # Windows PowerShell 5.1 can serialise arrays as {"value":[...],"Count":n}; this prevents it.
    Remove-TypeData System.Array -ErrorAction SilentlyContinue
}

function Format-Json([string]$Json) {
    # Indents compressed JSON with 4 spaces per level. ConvertTo-Json does this differently per version: Windows
    # PowerShell 5.1 aligns nested values with the length of the property name, PowerShell 7 uses 2 spaces.
    $text = New-Object System.Text.StringBuilder
    $level = 0
    # Tokens: a string, an empty object or array, a bracket, comma or colon, or a number / true / false / null
    foreach ($m in [regex]::Matches($Json, '"(?:[^"\\]|\\.)*"|\{\}|\[\]|[{}\[\],:]|[^\s"{}\[\],:]+')) {
        $token = $m.Value
        if ($token -eq '}' -or $token -eq ']') { $level--; [void]$text.AppendLine().Append(' ' * 4 * $level) }
        [void]$text.Append($token)
        if ($token -eq '{' -or $token -eq '[') { $level++; [void]$text.AppendLine().Append(' ' * 4 * $level) }
        elseif ($token -eq ',') { [void]$text.AppendLine().Append(' ' * 4 * $level) }
        elseif ($token -eq ':') { [void]$text.Append(' ') }
    }
    return $text.ToString()
}
function ConvertTo-SpecJson($Object) {
    # Windows PowerShell 5.1 escapes ' < > & as \u0027 \u003c \u003e \u0026. That is valid JSON, but hard to read;
    # write the plain characters instead (an escaped backslash before them is left alone).
    $json = ConvertTo-Json -InputObject $Object -Depth 30 -Compress
    foreach ($pair in @(@('0027', "'"), @('003c', '<'), @('003e', '>'), @('0026', '&'))) {
        $json = [regex]::Replace($json, '(?<!\\)((?:\\\\)*)\\u' + $pair[0], { param($m) $m.Groups[1].Value + $pair[1] }.GetNewClosure(), 'IgnoreCase')
    }
    return Format-Json $json
}
function Invoke-Api {
    param([string]$Uri, [string]$Method = 'GET', $Body, [hashtable]$Headers = @{})
    $p = @{ Uri = $Uri; Method = $Method; Headers = $Headers; ContentType = 'application/json'; TimeoutSec = [Math]::Max(30, $TimeoutSeconds) }
    if ($null -ne $Body) { $p.Body = if ($Body -is [string]) { $Body } else { ConvertTo-SpecJson $Body } }
    if ($SkipCertificateCheck -and $PSVersionTable.PSVersion.Major -ge 6) { $p.SkipCertificateCheck = $true }
    return Invoke-RestMethod @p
}
function Get-ApiError($Err) {
    $msg = $Err.Exception.Message
    try { if ($Err.ErrorDetails -and $Err.ErrorDetails.Message) { $j = $Err.ErrorDetails.Message | ConvertFrom-Json; if ($j.message) { $msg = $j.message } } } catch { }
    return $msg
}
function Get-VcfToken {
    param([string]$Fqdn, [pscredential]$Cred)
    $body = @{ username = $Cred.UserName; password = $Cred.GetNetworkCredential().Password }
    $r = Invoke-Api -Uri "https://$Fqdn/v1/tokens" -Method POST -Body $body
    return @{ Authorization = "Bearer $($r.accessToken)" }
}
function Get-VcSession {
    param([string]$Fqdn, [pscredential]$Cred)
    $pair = '{0}:{1}' -f $Cred.UserName, $Cred.GetNetworkCredential().Password
    $basic = [Convert]::ToBase64String([Text.Encoding]::UTF8.GetBytes($pair))
    $r = Invoke-Api -Uri "https://$Fqdn/api/session" -Method POST -Headers @{ Authorization = "Basic $basic" }
    return @{ 'vmware-api-session-id' = "$r".Trim('"') }
}
function Wait-Validation {
    param([string]$Uri, [hashtable]$Headers, [string]$Area)
    $deadline = (Get-Date).AddMinutes(30); $v = $null
    do {
        Start-Sleep -Seconds 10
        $v = Invoke-Api -Uri $Uri -Headers $Headers
        Write-Host ("    validation {0} ..." -f $v.executionStatus) -ForegroundColor DarkGray
    } while ($v.executionStatus -eq 'IN_PROGRESS' -and (Get-Date) -lt $deadline)
    return $v
}
function Write-ValidationChecks {
    param($Validation, [string]$Area)
    $status = if ($Validation.resultStatus -eq 'SUCCEEDED') { 'PASS' } else { 'FAIL' }
    Add-Result $Area 'Validation result' $status "$($Validation.executionStatus) / $($Validation.resultStatus)"
    $walk = {
        param($checks, $depth)
        foreach ($c in @($checks)) {
            if ($null -eq $c) { continue }
            if ($c.resultStatus -and $c.resultStatus -ne 'SUCCEEDED') {
                $msg = $c.description
                if ($c.PSObject.Properties['errorResponse'] -and $c.errorResponse) {
                    $msg += ': ' + $c.errorResponse.message
                    if ($c.errorResponse.PSObject.Properties['remediationMessage'] -and $c.errorResponse.remediationMessage) { $msg += ' Remediation: ' + $c.errorResponse.remediationMessage }
                }
                $st = if ($c.severity -eq 'WARNING' -or $c.resultStatus -eq 'WARNING') { 'WARN' } else { 'FAIL' }
                Add-Result $Area 'Validation check' $st $msg
            }
            if ($c.PSObject.Properties['nestedValidationChecks'] -and $c.nestedValidationChecks) { & $walk $c.nestedValidationChecks ($depth + 1) }
        }
    }
    if ($Validation.PSObject.Properties['validationChecks']) { & $walk $Validation.validationChecks 0 }
}
#endregion

#region ---------- Read the workbook ----------
Write-Host "VCF spec builder $ScriptVersion" -ForegroundColor Cyan
Write-Step "Reading workbook $WorkbookPath"
$sheetNames = 'VCF & VVF Planning', 'Deploy Management Domain', 'Configure Management Domain', 'Deploy Fleet Management Day-N'
$Script:Names = $null   # filled by the first read
$Script:Cells = Read-XlsxSheets -Path $WorkbookPath -SheetNames $sheetNames
foreach ($s in $sheetNames) { if (-not $Script:Cells.ContainsKey($s)) { Add-Result 'Workbook' "Sheet '$s'" 'FAIL' 'not found, or hidden - is this the VCF 9.1 Planning and Preparation Workbook?' } }
if (-not $Script:Cells.ContainsKey('Deploy Management Domain')) { throw "The workbook has no visible 'Deploy Management Domain' sheet." }
$Script:ByLabel = [ordered]@{}   # cell names that are not in the workbook -> the cell that was found by its label
$Script:NoCell = [ordered]@{}    # cells that were found neither by name nor by label -> the label
$Script:WB = @{}; $Script:ValueColumns = @{}
foreach ($s in 'Deploy Management Domain', 'Configure Management Domain', 'Deploy Fleet Management Day-N') {
    $Script:ValueColumns[$s] = Get-ValueColumn $Script:Cells[$s]
    if ($Script:Cells.ContainsKey($s) -and -not $Script:ValueColumns[$s]) { Add-Result 'Workbook' "Sheet '$s'" 'WARN' 'has no column "Your Value"; only cells with a name can be read' }
    $Script:WB[$s] = Get-SheetRows $s
}
$D = 'Deploy Management Domain'; $CM = 'Configure Management Domain'; $DN = 'Deploy Fleet Management Day-N'

$PL = 'VCF & VVF Planning'
$product = (Get-WbOption 'mgmt_domain_deployment_type_chosen' $PL 'Deployment Specification').Value
$optionCell = Get-WbOption 'vcf_granular_option_chosen' $PL 'Operation to be performed'
$wbOption = $optionCell.Value; if (-not $wbOption) { $wbOption = Get-WbValue $D 'Deploy' 'Deployment Type' }
$wbVersion = (Get-WbOption 'vcf_version_chosen' $PL 'VMware Cloud Foundation Deployment Version').Value
Add-Result 'Workbook' 'Product' 'INFO' "$product"
Add-Result 'Workbook' 'Deployment option' 'INFO' "$wbOption ($($optionCell.Where))"
if ($product -and $product -notmatch 'Cloud Foundation') { Add-Result 'Workbook' 'Product' 'FAIL' "'$product' is not supported in v1; only VMware Cloud Foundation." }

$stretchCell = Get-WbOption 'mgmt_stretched_cluster_chosen' $CM 'vSAN Stretched Cluster'
$stretchWanted = switch ($Stretch) { 'Include' { $true } 'Exclude' { $false } default { $stretchCell.Value -match '^Include' } }
$taskName = if ($Task) { $Task } else { 'Default' }
$doInstaller = $taskName -in 'Default', 'Installer', 'All'
$doCommission = $taskName -in 'Commission', 'All'
$doStretch = ($taskName -eq 'Stretch') -or ($taskName -in 'Default', 'All' -and $stretchWanted)
Add-Result 'Workbook' 'Task' 'INFO' ("{0}: {1}" -f $taskName, ((@(@('installer spec', $doInstaller), @('commission hosts', $doCommission), @('stretch spec', $doStretch)) | Where-Object { $_[1] } | ForEach-Object { $_[0] }) -join ', '))
Add-Result 'Workbook' 'vSAN Stretched Cluster' 'INFO' ("{0} = '{1}'{2}" -f $stretchCell.Where, $stretchCell.Value, $(if ($Stretch -ne 'Auto') { " (-Stretch $Stretch)" } else { '' }))
if ($taskName -eq 'Stretch' -and -not $stretchWanted) { Add-Result 'Workbook' 'vSAN Stretched Cluster' 'WARN' 'the workbook does not say "Include", but -Task Stretch builds the stretch spec anyway' }
if ($taskName -eq 'All' -and -not $stretchWanted) { Add-Result 'Workbook' 'vSAN Stretched Cluster' 'INFO' 'stretch spec not built: the workbook does not say "Include" (use -Stretch Include to override)' }

$workflow = $null
if ($doInstaller) {
    if (-not $DeploymentOption) {
        switch -Regex ($wbOption) {
            '^Deploy a new VCF fleet' { $DeploymentOption = 'NewFleet' }
            'VCF Instance in an existing' { $DeploymentOption = 'NewInstance' }
            'deferred components' { $DeploymentOption = 'DeferredComponents' }
            default { throw "Deployment option '$wbOption' is not supported. Supported: Deploy a new VCF fleet, Deploy a VCF Instance in an existing VCF fleet, Deploy deferred components. Use -DeploymentOption to override, or -Task Commission / Stretch." }
        }
    }
    $workflow = @{ NewFleet = 'VCF'; NewInstance = 'VCF_EXTEND'; DeferredComponents = 'VCF_COMPLETE' }[$DeploymentOption]
    Add-Result 'Workbook' 'Installer workflow' 'INFO' "$DeploymentOption -> workflowType $workflow"
}
if ($UseSampleValues) { Add-Result 'Workbook' 'Sample values' 'WARN' 'empty "Your Value" cells are filled with the workbook samples (-UseSampleValues). Do not deploy with these.' }
#endregion

#region ---------- Common values from 'Deploy Management Domain' ----------
if ($doInstaller) {
    $sddcId = Get-WbRequired $D 'General Information' 'Management domain name' -Name 'input_mgmt_sddc_domain' -What 'Management domain name'
    $instanceName = Get-WbRequired $D 'General Information' 'VCF Instance Name' -Name 'input_vcf_instance_name' -What 'VCF Instance Name'
}
else { $sddcId = Get-WbValue $D 'General Information' 'Management domain name' -Name 'input_mgmt_sddc_domain'; $instanceName = Get-WbValue $D 'General Information' 'VCF Instance Name' -Name 'input_vcf_instance_name' }
$needSwitches = $doInstaller -or $doStretch
$version = Get-WbValue $D 'General Information' 'Version' -Name 'vcf_version_chosen'; if (-not $version) { $version = $wbVersion }
$ceip = Test-Selected (Get-WbValue $D 'General Information' 'Enable Customer Experience Improvement Program' -Name 'mgmt_ceip_status_chosen')
$autoPw = Test-Selected (Get-WbValue $D 'Autogenerate password' 'Auto-generate passwords' -Name 'mgmt_domain_password_creation_chosen')
$wbSddcFqdn = Get-WbValue $D 'SDDC Manager' 'Appliance FQDN' -Name 'input_sddc_mgr_fqdn'
$wbVcFqdn = Get-WbValue $D 'vCenter' 'Appliance FQDN' -Name 'input_mgmt_vc_fqdn'
$script:SddcFromParam = [bool]$SddcManagerFqdn
if (-not $SddcManagerFqdn) { $SddcManagerFqdn = $wbSddcFqdn; if (-not $SddcManagerFqdn) { $SddcManagerFqdn = Get-WbValue $DN '' 'SDDC Manager FQDN' -Name 'input_flt_def_sddc_mgr_fqdn' } }
if (-not $VCenterFqdn) { $VCenterFqdn = $wbVcFqdn }

$teamMap = @{ 'route based on physical nic load' = 'loadbalance_loadbased'; 'route based on ip hash' = 'loadbalance_ip'; 'route based on source mac hash' = 'loadbalance_srcmac'
    'route based on the source of the port id' = 'loadbalance_srcid'; 'use explicit failover order' = 'failover_explicit' 
}
$nsxTeamMap = @{ 'route based on source mac hash' = 'LOADBALANCE_SRC_MAC'; 'route based on the source of the port id' = 'LOADBALANCE_SRCID'; 'use explicit failover order' = 'FAILOVER_ORDER' }
$swIndex = @{ primary = 1; secondary = 2; tertiary = 3 }

# Distributed switches (also used by the stretch spec)
$switchSections = @('Primary Distributed Switch', 'Secondary Distributed Switch Name', 'Tertiary Distributed Switch Name')
$traffic = [ordered]@{ MANAGEMENT = 'ESX Management'; VM_MANAGEMENT = 'VM Management'; FLEET_MANAGEMENT = 'VCF Management'; VMOTION = 'vMotion'; VSAN = 'vSAN'; NSX = 'NSX' }
# The same traffic in the cell names: port group (input_mgmt_cl01_az1_<name>_pg), teaming (mgmt_cl01_az1_<name>_..._chosen) and network (input_mgmt_az1_<name>_...)
$pgName = @{ MANAGEMENT = 'mgmt'; VM_MANAGEMENT = 'mgmt_vm'; FLEET_MANAGEMENT = 'vcf_mgmt'; VMOTION = 'vmotion'; VSAN = 'vsan' }
$teamName = @{ MANAGEMENT = 'mgmt'; VM_MANAGEMENT = 'mgmt_vm'; FLEET_MANAGEMENT = 'flt'; VMOTION = 'vmotion'; VSAN = 'vsan'; NSX = 'nsx' }
$trafficSwitch = @{}
foreach ($k in $traffic.Keys) {
    $rows = @($Script:WB[$D] | Where-Object { (Get-Norm $_.Section) -eq (Get-Norm ('Network Traffic: ' + $traffic[$k])) })
    $m = [regex]::Match((($rows | ForEach-Object { $_.Note }) -join ' '), '(?i)(primary|secondary|tertiary) distributed switch')
    $trafficSwitch[$k] = if ($m.Success) { $swIndex[$m.Groups[1].Value.ToLower()] } else { 1 }
}
$vdsCount = [int][Math]::Min(3, [int]($trafficSwitch.Values | Measure-Object -Maximum).Maximum)
$switches = @()
for ($i = 0; $i -lt $vdsCount; $i++) {
    $sec = $switchSections[$i]; $vds = "mgmt_cl01_vds0$($i + 1)"
    $name = if ($needSwitches) { Get-WbRequired $D $sec 'Distributed Switch Name' -Name "input_${vds}_name" -What "Switch $($i+1) name" } else { Get-WbValue $D $sec 'Distributed Switch Name' -Name "input_${vds}_name" }
    $mtu = Get-WbValue $D $sec 'MTU' -Name "input_${vds}_mtu"; if (-not $mtu) { $mtu = '9000' }
    $type = Get-WbValue $D $sec 'Type' -Name "${vds}_link_type_chosen"
    if ($type -match 'LAG' -and $needSwitches) { Add-Result 'Workbook' "Switch $($i+1)" 'FAIL' 'is set to VDS LAG. LAG uplinks are not supported in v1 (lagSpecs are not written).' }
    $nUp = 0; [void][int]::TryParse((Get-WbValue $D $sec 'Number of Uplinks' -Name "input_${vds}_uplink_count"), [ref]$nUp); if ($nUp -lt 1) { $nUp = 2 }
    $nics = @()
    for ($u = 1; $u -le $nUp; $u++) {
        $nic = if ($needSwitches) { Get-WbRequired $D $sec "uplink$u" -Name "input_${vds}_uplink$u" -What "Switch $($i+1) uplink$u vmnic" } else { Get-WbValue $D $sec "uplink$u" -Name "input_${vds}_uplink$u" }
        $nics += [pscustomobject]@{ Uplink = "uplink$u"; Vmnic = $nic }
    }
    $switches += [pscustomobject]@{ Index = $i + 1; Name = $name; Mtu = $mtu; Nics = $nics }
}
Add-Result 'Workbook' 'Distributed switches' 'INFO' ("{0} switch(es), profile '{1}'" -f $vdsCount, (Get-WbValue $D 'Distributed Switch Profile' 'Selected Profile' -Name 'mgmt_cl01_vds_profile_chosen'))

function Get-UplinkStates([string]$Key, [int]$SwitchIndex) {
    $sw = $switches | Where-Object { $_.Index -eq $SwitchIndex } | Select-Object -First 1
    $act = @(); $stb = @()
    if (-not $sw) { return [pscustomobject]@{ Active = @(); Standby = @() } }
    $i = 0
    foreach ($n in @($sw.Nics)) {
        $i++
        $st = Get-WbValue $D "Network Traffic: $($traffic[$Key])" "uplink$i" -Name "mgmt_cl01_az1_$($teamName[$Key])_uplink${i}_chosen"
        if ($st -match 'Standby') { $stb += $n.Uplink } elseif ($st -match 'Unused') { } else { $act += $n.Uplink }
    }
    return [pscustomobject]@{ Active = $act; Standby = $stb }
}
#endregion

#region ---------- Installer spec: new fleet / new instance ----------
function Get-NetworkSpec([string]$Key, [string]$Section, [switch]$Ranges, [string]$SourceKey, [string]$SourceSection) {
    # SourceKey and SourceSection: the network to read the VLAN and subnet from, when this network shares them.
    if (-not $SourceSection) { $SourceSection = $Section; $SourceKey = $Key }
    $net = "input_mgmt_az1_$($pgName[$Key])"; $srcNet = "input_mgmt_az1_$($pgName[$SourceKey])"
    $lbl = $traffic[$Key]
    $gw = Get-WbRequired $D $SourceSection 'IPv4 gateway' -Name "${srcNet}_gateway_cidr" -What "$SourceSection gateway (CIDR)"
    $info = Get-CidrInfo $gw
    if (-not $info -and -not (Test-Missing $gw)) { Add-Result 'Workbook' "$Section gateway" 'FAIL' "'$gw' is not in CIDR form (10.11.11.1/24)" }
    $sw = $trafficSwitch[$Key]
    $team = Get-UplinkStates $Key $sw
    $lb = $teamMap[(Get-Norm (Get-WbValue $D "Network Traffic: $lbl" 'Load Balancing' -Name "mgmt_cl01_az1_$($teamName[$Key])_lbt_chosen"))]; if (-not $lb) { $lb = 'loadbalance_loadbased' }
    $o = [ordered]@{ networkType = $Key
        subnet                   = if ($info) { $info.Subnet } else { $gw }
        gateway                  = if ($info) { $info.Gateway } else { $gw }
        vlanId                   = ConvertTo-IntOrText (Get-WbRequired $D $SourceSection 'VLAN ID' -Name "${srcNet}_vlan" -What "$SourceSection VLAN ID")
        mtu                      = ConvertTo-IntOrText (Get-WbRequired $D $SourceSection 'MTU' -Name "${srcNet}_mtu" -What "$SourceSection MTU") 
    }
    if ($Ranges) {
        $o.includeIpAddressRanges = @([ordered]@{ startIpAddress = (Get-WbRequired $D $Section 'IPv4 address Range From' -Name "${net}_pool_start_ip" -What "$Section range from"); endIpAddress = (Get-WbRequired $D $Section 'IPv4 address Range To' -Name "${net}_pool_end_ip" -What "$Section range to") })
    }
    $o.teamingPolicy = $lb; $o.activeUplinks = @($team.Active); $o.standbyUplinks = @($team.Standby)
    $o.portGroupKey = Get-WbRequired $D "Network Traffic: $lbl" 'Distributed PortGroup Name' -Name "input_mgmt_cl01_az1_$($pgName[$Key])_pg" -What "$lbl port group name"
    return $o
}

function Build-InstallerSpec {
    $pw = { param($o, $k, $sec, $lab, $what, $name) if (-not $autoPw) { $o[$k] = Get-WbRequired $D $sec $lab -Name $name -What $what } }
    $spec = [ordered]@{ sddcId = $sddcId; vcfInstanceName = $instanceName; workflowType = $workflow; version = $version; ceipEnabled = $ceip }

    $existing = [ordered]@{ 'I have an existing VCF Operations' = 'mgmt_domain_existing_vcf_operations_chosen'; 'I have an existing vCenter' = 'mgmt_domain_existing_vcenter_chosen'; 'The existing vCenter is registered with NSX Manager' = 'mgmt_domain_existing_nsx_manager_chosen' }
    foreach ($e in $existing.Keys) { if (Test-Selected (Get-WbValue $D 'Existing Components' $e -Name $existing[$e])) { Add-Result 'Workbook' $e 'FAIL' 'converging existing components is not supported in v1; useExistingDeployment is written as false' } }
    if (Test-Selected (Get-WbValue $D 'IP Scheme' 'Dual stack networking' -Name 'mgmt_dual_stack_networking_chosen')) { Add-Result 'Workbook' 'Dual stack networking' 'FAIL' 'not supported in v1; IPv4 only is written' }

    $dns1 = Get-WbRequired $D 'DNS' 'Server #1' -Name 'input_region_dns1_ip' -What 'DNS server 1'
    $dns2 = Get-WbValue $D 'DNS' 'Server #2' -Name 'input_region_dns2_ip'
    $spec.dnsSpec = [ordered]@{ nameservers = @(@($dns1, $dns2) | Where-Object { $_ }); subdomain = (Get-WbRequired $D 'DNS suffix' 'Default hostname DNS suffix' -Name 'input_parent_dns_zone' -What 'DNS suffix') }
    $spec.ntpServers = @(@((Get-WbRequired $D 'NTP' 'Server #1' -Name 'input_region_ntp1_server' -What 'NTP server 1'), (Get-WbValue $D 'NTP' 'Server #2' -Name 'input_region_ntp2_server')) | Where-Object { $_ })

    # vCenter
    $vc = [ordered]@{ vcenterHostname = (Get-WbRequired $D 'vCenter' 'Appliance FQDN' -Name 'input_mgmt_vc_fqdn' -What 'vCenter FQDN')
        rootVcenterPassword           = (Get-WbRequired $D 'vCenter' 'Root Password' -Name 'input_vcenter_root_password' -What 'vCenter root password (required even with auto-generated passwords)') 
    }
    & $pw $vc 'adminUserSsoPassword' 'vCenter' 'Administrator Password' 'vCenter SSO administrator password' 'input_administrator_vsphere_local_password'
    $custom = Test-Selected (Get-WbValue $D '' 'Customize appliance sizing during install' -Name 'mgmt_set_appliance_size_chosen')
    # vmSize: the vCenter size with customized sizing, otherwise the deployment size.
    # storageSize: "default" and empty become lstorage, as the VCF Installer writes them.
    $vcSize = if ($custom) { Get-WbValue $D 'vCenter' 'Appliance Size' -Name 'mgmt_vcenter_appliance_size_chosen' } else { Get-WbValue $D 'Scale Options' 'Size' -Name 'mgmt_domain_vcf_operations_size_chosen' }
    $vc.vmSize = if ($vcSize) { $vcSize.ToLower() } else { 'small' }
    $vcStorage = Get-WbValue $D 'vCenter' 'Appliance Storage Size' -Name 'mgmt_vcenter_storage_size_chosen'
    $vc.storageSize = if ($vcStorage -and $vcStorage -notmatch '^default$') { $vcStorage.ToLower() } else { 'lstorage' }
    $vc.useExistingDeployment = $false
    $vc.ssoDomain = Get-WbRequired $D 'vCenter' 'Domain Name' -Name 'input_mgmt_sso_domain' -What 'SSO domain'
    $spec.vcenterSpec = $vc
    $spec.clusterSpec = [ordered]@{ clusterName = (Get-WbRequired $D 'vCenter' 'Cluster Name' -Name 'input_mgmt_cl01_cluster' -What 'Cluster name'); datacenterName = (Get-WbRequired $D 'vCenter' 'Datacenter Name' -Name 'input_mgmt_datacenter' -What 'Datacenter name') }

    # Storage
    $storage = Get-WbValue $D 'Storage Options' 'Storage Option' -Name 'mgmt_principal_storage_chosen'
    $vsan = [ordered]@{ datastoreName = (Get-WbRequired $D 'Storage' 'Datastore Name' -Name 'input_mgmt_cl01_vsan_datastore' -What 'vSAN datastore name') }
    if ($storage -match 'OSA') {
        $vsan.failuresToTolerate = ConvertTo-IntOrText (Get-WbValue $D 'Storage Options' 'Failures to Tolerate' -Name 'mgmt_cl01_vsan_ftt_chosen')
        $vsan.vsanDedup = Test-Selected (Get-WbValue $D 'Storage Options' 'Activate vSAN Deduplication' -Name 'mgmt_cl01_vsan_dedupe_compression_chosen')
    }
    elseif ($storage -match 'ESA' -or -not $storage) { $vsan.esaConfig = [ordered]@{ enabled = $true } }
    else { Add-Result 'Workbook' 'Storage option' 'FAIL' "'$storage' is not supported in v1 (vSAN ESA/OSA only)" }
    if (Test-Selected (Get-WbValue $D 'Storage Options' 'Activate vSAN Data-in-Transit' -Name 'mgmt_cl01_vsan_data_in_transit_chosen')) {
        # The API takes minutes; vSAN accepts 30 to 10080. Rekey mode decides which of the two interval cells counts.
        if ((Get-WbValue $D 'Storage' 'Rekey mode' -Name 'mgmt_cl01_vsan_dit_rekey_type_chosen') -match 'Custom') {
            $rk = Get-WbRequired $D 'Storage' 'Rekey interval - Custom' -Name 'input_mgmt_vsan_dit_rekey_custom_interval' -What 'vSAN rekey interval - Custom (minutes)'
            $min = ConvertTo-IntOrText $rk
        }
        else {
            $rk = Get-WbRequired $D 'Storage' 'Rekey interval - Default' -Name 'input_mgmt_vsan_dit_rekey_default_interval' -What 'vSAN rekey interval - Default'
            $min = if ($rk -match '^\s*(\d{1,4})\s*(hour|day)s?\s*$') { [int]$Matches[1] * $(if ($Matches[2] -eq 'day') { 1440 } else { 60 }) } else { $rk }
        }
        if (-not (Test-Missing $min) -and ($min -isnot [int] -or $min -lt 30 -or $min -gt 10080)) { Add-Result 'Workbook' 'vSAN rekey interval' 'FAIL' "'$rk' is not an interval from 30 to 10080 minutes (7 days)" }
        $vsan.encryptionConfig = [ordered]@{ dataInTransitConfig = [ordered]@{ enable = $true; rekeyInterval = $min } }
    }
    $spec.datastoreSpec = [ordered]@{ vsanSpec = $vsan }

    # NSX
    $nsx = [ordered]@{}
    $nsxSize = Get-WbValue $D 'NSX Manager' 'Appliance Size' -Name 'mgmt_nsxt_appliance_size_chosen'   # filled in even without customized sizing
    $nsx.nsxtManagerSize = if ($nsxSize) { $nsxSize.ToLower() } else { 'medium' }
    $nsx.nsxtManagers = @(1..3 | ForEach-Object { [ordered]@{ hostname = (Get-WbRequired $D 'NSX Manager' "Appliance $_ FQDN" -Name "input_mgmt_nsxt_mgr$('abc'[$_ - 1])_fqdn" -What "NSX Manager appliance $_ FQDN") } })
    $nsx.vipFqdn = Get-WbRequired $D 'NSX Manager' 'Cluster FQDN' -Name 'input_mgmt_nsxt_vip_fqdn' -What 'NSX Manager cluster (VIP) FQDN'
    $nsx.useExistingDeployment = $false
    & $pw $nsx 'nsxtAdminPassword' 'NSX Manager' 'Administrator Password' 'NSX admin password' 'input_nsxt_lm_admin_password'
    & $pw $nsx 'nsxtAuditPassword' 'NSX Manager' 'Audit Password' 'NSX audit password' 'input_nsxt_lm_audit_password'
    & $pw $nsx 'rootNsxtManagerPassword' 'NSX Manager' 'Root Password' 'NSX root password' 'input_nsxt_lm_root_password'
    $nsx.transportVlanId = ConvertTo-IntOrText (Get-WbRequired $D 'Host Overlay Network' 'VLAN ID' -Name 'input_mgmt_az1_host_overlay_vlan' -What 'Host overlay VLAN ID')
    if ((Get-WbValue $D 'Host Overlay Network' 'IP Assignment' -Name 'mgmt_host_overlay_addressing_chosen') -notmatch 'DHCP') {
        $tgw = Get-WbRequired $D 'Host Overlay Network' 'Gateway CIDR' -Name 'input_mgmt_az1_host_overlay_gateway_cidr' -What 'Host overlay gateway (CIDR)'
        $ti = Get-CidrInfo $tgw
        $poolPfx = if (Test-Missing $sddcId) { 'mgmt' } else { $sddcId }
        $nsx.ipAddressPoolSpec = [ordered]@{ name = "$poolPfx-ip-pool01-host"; description = 'ESX Host Overlay TEP IP Pool'
            subnets = @([ordered]@{ cidr = $(if ($ti) { $ti.Subnet } else { $tgw }); gateway = $(if ($ti) { $ti.Gateway } else { $tgw })
                    ipAddressPoolRanges = @([ordered]@{ start = (Get-WbRequired $D 'Host Overlay Network' 'IP address Range From' -Name 'input_mgmt_az1_host_overlay_pool_start_ip' -What 'TEP range from'); end = (Get-WbRequired $D 'Host Overlay Network' 'IP address Range To' -Name 'input_mgmt_az1_host_overlay_pool_end_ip' -What 'TEP range to') }) 
                })
        }
        Add-Result 'Workbook' 'TEP pool name' 'INFO' "not in the workbook; using '$poolPfx-ip-pool01-host'"
    }
    if ((Get-WbValue $D 'VPC Network Configuration' 'VPC Gateway Connectivity' -Name 'mgmt_nsx_overlay_transit_gateway_chosen') -match 'Distributed') {
        $nsx.vpcSpec = [ordered]@{ dtgwSpec = [ordered]@{ vlan = ConvertTo-IntOrText (Get-WbRequired $D 'VPC Gateway Connectivity' 'VLAN ID' -What 'Transit gateway VLAN')
                gatewayCidr                                    = (Get-WbRequired $D 'VPC Gateway Connectivity' 'Gateway CIDR IPv4' -What 'Transit gateway CIDR')
                externalIpBlockCidr                            = (New-Missing -What 'VPC external IP block CIDR (required by the API for distributed connectivity)' -Where 'not in the workbook') 
            } 
        }
    }
    $spec.nsxtSpec = $nsx

    # Hosts
    $byLabel = @{}
    foreach ($r in $Script:WB[$D]) { if ($r.NSection -eq 'add hosts' -and $r.Label -match '^Host #(\d+) FQDN') { $byLabel[[int]$Matches[1]] = $r } }
    $hostRows = @(Get-NumberedRows 'input_mgmt_az1_host{0}_fqdn' $byLabel)
    $hostNames = @($hostRows | ForEach-Object { Get-RowValue $_ } | Where-Object { $_ })
    if ($UseSampleValues) { $hostNames = @($hostNames | Select-Object -First $SampleHostCount) }
    if (-not $hostNames) { $hostNames = @((New-Missing -What 'ESX host FQDNs' -Where (Get-RowsPlace $hostRows "'$D' Add Hosts"))) }
    $esxPw = Get-WbRequired $D 'Add Hosts' 'ESX Root Password' -Name 'input_esxi_root_password' -What 'ESX root password'
    $spec.hostSpecs = @($hostNames | ForEach-Object {
            $tp = if (Test-Missing $_) { 'MISSING: SSL thumbprint (host FQDN missing)' } else { New-Missing -What "SSL thumbprint of $_" -Where 'read from the host by this script; run without -Offline' }
            [ordered]@{ hostname = $_; credentials = [ordered]@{ username = 'root'; password = $esxPw }; sslThumbprint = $tp } })

    # Networks
    $vmMode = Get-WbValue $D 'Network Options' 'VM management network' -Name 'mgmt_dpg_reuse_chosen'
    $vcfMode = Get-WbValue $D 'Network Options' 'VCF management network' -Name 'mgmt_vcf_management_network_chosen'
    $nets = @()
    $nets += Get-NetworkSpec 'MANAGEMENT' 'ESX Management Network'
    if ($vmMode -match 'ESX') { $nets += Get-NetworkSpec 'VM_MANAGEMENT' 'VM Management Network' -SourceKey 'MANAGEMENT' -SourceSection 'ESX Management Network' }
    else { $nets += Get-NetworkSpec 'VM_MANAGEMENT' 'VM Management Network' }
    $fleetDedicated = $vcfMode -match 'separate|dedicated'
    if ($fleetDedicated -and $VcfManagementNetworkAs -ne 'XRegion') {
        $nets += Get-NetworkSpec 'FLEET_MANAGEMENT' 'VCF Management Network'
        Add-Result 'Installer spec' 'VCF management network' 'WARN' 'written as networkType FLEET_MANAGEMENT. That type is in the 9.1.1 API schema but not in Broadcom''s examples; confirm with the installer validation (or use -VcfManagementNetworkAs XRegion).'
    }
    $nets += Get-NetworkSpec 'VMOTION' 'vMotion Network' -Ranges
    $nets += Get-NetworkSpec 'VSAN' 'vSAN Network' -Ranges
    $spec.networkSpecs = @($nets)

    # Distributed switches
    $nsxSw = $trafficSwitch['NSX']
    $nsxTeam = Get-UplinkStates 'NSX' $nsxSw
    $nsxPolicy = $nsxTeamMap[(Get-Norm (Get-WbValue $D 'Network Traffic: NSX' 'Load Balancing' -Name 'mgmt_cl01_az1_nsx_lbt_chosen'))]; if (-not $nsxPolicy) { $nsxPolicy = 'LOADBALANCE_SRCID' }
    $opMode = $null
    if (-not (Test-Selected (Get-WbValue $D 'Network Traffic: NSX' 'Apply default operation mode' -Name 'mgmt_nsx_default_operation_mode_chosen'))) {
        $opMode = @{ 'standard' = 'STANDARD'; 'enhanced datapath standard' = 'ENS_INTERRUPT'; 'enhanced datapath dedicated' = 'ENS' }[(Get-Norm (Get-WbValue $D 'Network Traffic: NSX' 'Operational Mode' -Name 'mgmt_nsx_operation_mode_chosen'))]
    }
    # Overlay transport zone: the VCF Installer's default name for the management domain, or an agreed name.
    $tzName = if ($OverlayTransportZoneName) { $OverlayTransportZoneName.Trim() } else { 'overlay-tz-mgmt-nsxt' }
    Add-Result 'Installer spec' 'Overlay transport zone' 'INFO' ("'{0}' ({1})" -f $tzName, $(if ($OverlayTransportZoneName) { '-OverlayTransportZoneName' } else { 'VCF Installer default' }))
    $dvs = @()
    foreach ($sw in $switches) {
        $o = [ordered]@{ dvsName = $sw.Name }
        $onThis = @($nets | Where-Object { $trafficSwitch[$_.networkType] -eq $sw.Index } | ForEach-Object { $_.networkType })
        if ($onThis) { $o.networks = $onThis }
        if ($sw.Index -eq $nsxSw) {
            $cfg = [ordered]@{}; if ($opMode) { $cfg.hostSwitchOperationalMode = $opMode }
            $cfg.transportZones = @([ordered]@{ name = $tzName; transportType = 'OVERLAY' })
            $o.nsxtSwitchConfig = $cfg
        }
        $o.mtu = ConvertTo-IntOrText $sw.Mtu
        $o.vmnicsToUplinks = @($sw.Nics | ForEach-Object { [ordered]@{ id = $_.Vmnic; uplink = $_.Uplink } })
        if ($sw.Index -eq $nsxSw) { $o.nsxTeamings = @([ordered]@{ policy = $nsxPolicy; standByUplinks = @($nsxTeam.Standby); activeUplinks = @($nsxTeam.Active) }) }
        $dvs += $o
    }
    $spec.dvsSpecs = @($dvs)

    # SDDC Manager
    $sm = [ordered]@{ hostname = (Get-WbRequired $D 'SDDC Manager' 'Appliance FQDN' -Name 'input_sddc_mgr_fqdn' -What 'SDDC Manager FQDN'); useExistingDeployment = $false }
    & $pw $sm 'rootPassword' 'SDDC Manager' 'Root Password' 'SDDC Manager root password' 'input_sddc_mgr_root_password'
    & $pw $sm 'sshPassword' 'SDDC Manager' 'VCF Password' 'SDDC Manager vcf user password' 'input_sddc_mgr_vcf_password'
    & $pw $sm 'localUserPassword' 'SDDC Manager' 'Administrator Password' 'SDDC Manager admin@local password' 'input_sddc_mgr_admin_local_password'
    $spec.sddcManagerSpec = $sm

    if ($fleetDedicated -and $VcfManagementNetworkAs -ne 'NetworkSpec') {
        $fi = Get-CidrInfo (Get-WbValue $D 'VCF Management Network' 'IPv4 gateway' -Name 'input_mgmt_az1_vcf_mgmt_gateway_cidr')
        $spec.vcfManagementComponentsInfrastructureSpec = [ordered]@{ xRegionNetwork = [ordered]@{
                networkName = (Get-WbRequired $D 'Network Traffic: VCF Management' 'Distributed PortGroup Name' -Name 'input_mgmt_cl01_az1_vcf_mgmt_pg' -What 'VCF management port group')
                gateway     = $(if ($fi) { $fi.Gateway } else { New-Missing -What 'VCF management gateway' -Where "'$D' VCF Management Network" })
                subnetMask  = $(if ($fi) { $fi.MaskText } else { New-Missing -What 'VCF management subnet mask' -Where "'$D' VCF Management Network" }) 
            } 
        }
    }

    # Scale
    $model = Get-WbValue $D 'Scale Options' 'Deployment model' -Name 'mgmt_domain_vcf_operations_ha_mode_chosen'; $size = Get-WbValue $D 'Scale Options' 'Size' -Name 'mgmt_domain_vcf_operations_size_chosen'
    $ha = $model -notmatch 'Simple'
    $sizeL = if ($size) { $size.ToLower() } else { 'small' }

    # VCF management services
    $vsp = [ordered]@{ platformFqdn = (Get-WbRequired $D 'VCF Management Services' 'VCF services runtime FQDN' -Name 'input_flt_sr_fqdn' -What 'VCF services runtime FQDN')
        instanceFqdn                = (Get-WbRequired $D 'VCF Management Services' 'Instance components FQDN' -Name 'input_flt_ic_fqdn' -What 'Instance components FQDN') 
    }
    if ($DeploymentOption -eq 'NewFleet') { $vsp.fleetFqdn = Get-WbRequired $D 'VCF Management Services' 'Fleet components FQDN' -Name 'input_flt_fc_fqdn' -What 'Fleet components FQDN' }
    $vsp.size = if ($ha -and $sizeL -eq 'small') { 'small_ha' } else { $sizeL }
    $vsp.internalClusterCidrIpv4 = Get-WbRequired $D 'VCF Management Services' 'Internal cluster CIDR IPv4' -Name 'flt_vcfms_k8s_cluster_cidr_chosen' -What 'VCF services runtime internal CIDR'
    $vsp.ipv4Pool = [ordered]@{ ipRange = [ordered]@{ startIpAddress = (Get-WbRequired $D 'VCF Management Services IP Range' 'IPv4 address Range From' -Name 'input_flt_vcfms_node_pool_start_ip' -What 'VCF management services IP range from')
            endIpAddress                                             = (Get-WbRequired $D 'VCF Management Services IP Range' 'IPv4 address Range To' -Name 'input_flt_vcfms_node_pool_end_ip' -What 'VCF management services IP range to') 
        } 
    }
    & $pw $vsp 'systemUserPassword' 'VCF Management Services' 'System User password' 'vmware-system-user password' 'input_vcfms_system_password'
    # Not in the public API definition, but present in the spec the VCF Installer saves after a deployment.
    if (-not (Test-Missing $sddcId)) {
        $vsp.name = "$sddcId-vmsp-01"
        Add-Result 'Installer spec' 'vspClusterSpec.name' 'INFO' "'$($vsp.name)', as in the spec the VCF Installer saves after a deployment (not in the public API definition)"
    }
    $spec.vspClusterSpec = $vsp

    $defer = Test-Selected (Get-WbValue $D 'Network Options' 'Deploy VCF Operat' -Name 'mgmt_domain_ops_automation_later_chosen')
    if ($defer) {
        Add-Result 'Installer spec' 'Deferred components' 'INFO' 'workbook defers VCF Operations, VCF Automation, cloud proxy and license server; they are left out. Run this script again with the deployment option "Deploy deferred components" after bring-up.'
    }
    $skipAuto = Test-Selected (Get-WbValue $D 'Existing Components' 'I have an existing VCF Automation' -Name 'mgmt_domain_vcf_automation_later_chosen')
    if (-not $defer -and -not $skipAuto -and $DeploymentOption -eq 'NewFleet') {
        $a = [ordered]@{ ipPool = (Expand-IPRange (Get-WbValue $D 'VCF Automation IP Range' 'IPv4 address Range From' -Name 'input_flt_auto_node_pool_start_ip') (Get-WbValue $D 'VCF Automation IP Range' 'IPv4 address Range To' -Name 'input_flt_auto_node_pool_end_ip'))
            hostname            = (Get-WbRequired $D 'VCF Automation' 'VCF Automation FQDN' -Name 'input_xreg_vra_virtual_fqdn' -What 'VCF Automation FQDN')
            platformFqdn        = (Get-WbRequired $D 'VCF Automation' 'VCF services runtime FQDN' -Name 'input_flt_auto_sr_fqdn' -What 'VCF Automation services runtime FQDN')
            internalClusterCidr = (Get-WbRequired $D 'VCF Automation' 'Internal Cluster CIDR IPv4' -Name 'xreg_vra_k8s_cluster_cidr_chosen' -What 'VCF Automation internal CIDR')
            nodePrefix          = (Get-WbRequired $D 'VCF Automation' 'Node Prefix' -Name 'input_xreg_vra_prefix' -What 'VCF Automation node prefix') 
        }
        if (-not $a.ipPool -or @($a.ipPool).Count -eq 0) { $fr = Find-WbRow $D 'VCF Automation IP Range' 'IPv4 address Range From' -Name 'input_flt_auto_node_pool_start_ip'; $a.ipPool = @((New-Missing -What 'VCF Automation IP range' -Where $(if ($fr) { "'$D'!$($fr.Cell) and the cell below" } else { "'$D' VCF Automation IP Range" }))) }
        & $pw $a 'adminUserPassword' 'VCF Automation' 'Administrator Password' 'VCF Automation admin password' 'input_xreg_vra_admin_password'
        $spec.vcfAutomationSpec = $a
    }
    if ($DeploymentOption -eq 'NewFleet') { $spec.vidbSpec = [ordered]@{ hostname = (Get-WbRequired $D 'VCF Management Services' 'Identity Broker FQDN' -Name 'input_flt_vidb_vip_fqdn' -What 'Identity broker FQDN') } }
    else { $idb = Get-WbValue $D 'VCF Management Services' 'Identity Broker FQDN' -Name 'input_flt_vidb_vip_fqdn'; if ($idb) { $spec.vidbSpec = [ordered]@{ hostname = $idb } } }

    if (-not $defer) {
        $ops = [ordered]@{}
        if ($DeploymentOption -eq 'NewInstance') {
            $ops.useExistingDeployment = $true
            $ops.adminUserPassword = Get-WbRequired $D 'VCF Operations' 'Administrator Password' -Name 'input_xreg_vrops_admin_password' -What 'Existing VCF Operations admin password'
            $master = Get-WbRequired $D 'VCF Operations' 'Primary node FQDN' -Name 'input_xreg_vrops_nodea_fqdn' -What 'Existing VCF Operations primary node FQDN'
            $ops.nodes = @([ordered]@{ hostname = $master; type = 'master'; sslThumbprint = (New-Missing -What "SSL thumbprint of $master" -Where 'read by this script; run without -Offline') })
        }
        else {
            $opsSize = $sizeL; if ($custom) { $cs = Get-WbValue $D 'VCF Operations' 'Appliance Size' -Name 'mgmt_vcfops_appliance_size_chosen'; if ($cs) { $opsSize = $cs.ToLower() } }
            $ops.applianceSize = $opsSize; $ops.useExistingDeployment = $false
            & $pw $ops 'adminUserPassword' 'VCF Operations' 'Administrator Password' 'VCF Operations admin password' 'input_xreg_vrops_admin_password'
            $lbf = Get-WbValue $D 'Load Balancer' 'Load Balancer FQDN' -Name 'input_xreg_vrops_virtual_fqdn'; if ($lbf -and $ha) { $ops.loadBalancerFqdn = $lbf }
            $nodes = @([ordered]@{ hostname = (Get-WbRequired $D 'VCF Operations' 'Primary node FQDN' -Name 'input_xreg_vrops_nodea_fqdn' -What 'VCF Operations primary node FQDN'); type = 'master' })
            if ($ha) {
                $nodes += [ordered]@{ hostname = (Get-WbRequired $D 'VCF Operations' 'Replica node FQDN' -Name 'input_xreg_vrops_nodeb_fqdn' -What 'VCF Operations replica node FQDN'); type = 'replica' }
                $dn = Get-WbValue $D 'VCF Operations' 'Data node FQDN' -Name 'input_xreg_vrops_nodec_fqdn'
                if ($dn -and $sizeL -ne 'small') { $nodes += [ordered]@{ hostname = $dn; type = 'data' } }
            }
            if (-not $autoPw) { $rp = Get-WbRequired $D 'VCF Operations' 'Primary Node Root Password' -Name 'input_xreg_vrops_root_password' -What 'VCF Operations root password'; foreach ($n in $nodes) { $n.rootUserPassword = $rp } }
            $ops.nodes = $nodes
        }
        $spec.vcfOperationsSpec = $ops
        $cp = [ordered]@{ hostname = (Get-WbRequired $D 'Cloud Proxy' 'FQDN' -Name 'input_xreg_vrops_collector_fqdn' -What 'Cloud proxy FQDN') }
        if ($custom) { $cps = Get-WbValue $D 'Cloud Proxy' 'Appliance Size' -Name 'mgmt_vcfops_collector_size_chosen'; if ($cps) { $cp.applianceSize = $cps.ToLower() } }
        & $pw $cp 'rootUserPassword' 'Cloud Proxy' 'Root Password' 'Cloud proxy root password' 'input_xreg_vrops_collector_root_password'
        $spec.vcfOperationsCollectorSpec = $cp
        $spec.licenseServerSpec = [ordered]@{ hostname = (Get-WbRequired $D 'License Server' 'FQDN' -Name 'input_flt_lc_fqdn' -What 'License server FQDN') }
    }
    # Fleet and instance services, as in the spec the VCF Installer saves after a deployment.
    # hostname is not in the public API definition; a new instance has no fleet components FQDN.
    $fleetLcm = [ordered]@{}
    if ($DeploymentOption -eq 'NewFleet') { $fleetLcm.hostname = $vsp.fleetFqdn }
    $spec.fleetLcmSpec = $fleetLcm
    $spec.sddcLcmSpec = [ordered]@{ hostname = $vsp.instanceFqdn }
    $spec.fleetDepotSpec = [ordered]@{}
    $spec.telemetryAcceptorSpec = [ordered]@{}
    $spec.saltSpec = [ordered]@{}
    $spec.saltRaasSpec = [ordered]@{}
    return $spec
}
#endregion

#region ---------- Installer spec: deferred components ----------
function Build-DeferredSpec {
    # Labels count only between these two headers; the part about VCF Automation below it has the same labels.
    $F = Find-HeaderRow $DN 'Deploy Deferred Components'
    $T = Find-HeaderRow $DN 'Deploy VCF Automation' -After $F; if (-not $T) { $T = [int]::MaxValue }
    $g = { param($sec, $lab, $what, $name) Get-WbRequired $DN $sec $lab -Name $name -What $what -From $F -To $T }
    $o = { param($sec, $lab, $name) Get-WbValue $DN $sec $lab -Name $name -From $F -To $T }
    $auto = Test-Selected (& $o '' 'Autogenerate password' 'flt_def_vcf_custom_passwords_chosen')
    $spec = [ordered]@{ sddcId = $sddcId; workflowType = 'VCF_COMPLETE' }
    $vcFqdn = if ($VCenterFqdn) { $VCenterFqdn } else { New-Missing -What 'vCenter FQDN' -Where "'$D' vCenter / Appliance FQDN" }
    $spec.vcenterSpec = [ordered]@{ vcenterHostname = $vcFqdn; sslThumbprint = (New-Missing -What "SSL thumbprint of $vcFqdn" -Where 'read by this script; run without -Offline')
        adminUserSsoPassword = (& $g '' 'SSO Administrator password' 'SSO administrator password' 'input_flt_def_administrator_vsphere_local_password'); adminUserSsoUsername = (& $g '' 'SSO Administrator username' 'SSO administrator user' 'input_flt_def_administrator_vsphere_local_username'); useExistingDeployment = $true 
    }
    $smFqdn = if ($PSBoundParameters.ContainsKey('SddcManagerFqdn') -or $script:SddcFromParam) { $SddcManagerFqdn } else { & $g '' 'SDDC Manager FQDN' 'SDDC Manager FQDN' 'input_flt_def_sddc_mgr_fqdn' }
    $spec.sddcManagerSpec = [ordered]@{ useExistingDeployment = $true; sslThumbprint = (New-Missing -What "SSL thumbprint of $smFqdn" -Where 'read by this script; run without -Offline')
        rootPassword = (Get-WbRequired $D 'SDDC Manager' 'Root Password' -Name 'input_sddc_mgr_root_password' -What 'Existing SDDC Manager root password (VCF Installer > Review Passwords if it was auto-generated)')
        hostname = $smFqdn
        sshPassword = (Get-WbRequired $D 'SDDC Manager' 'VCF Password' -Name 'input_sddc_mgr_vcf_password' -What 'Existing SDDC Manager vcf password (VCF Installer > Review Passwords if it was auto-generated)')
        localUserPassword = (Get-WbRequired $D 'SDDC Manager' 'Administrator Password' -Name 'input_sddc_mgr_admin_local_password' -What 'Existing SDDC Manager admin@local password (VCF Installer > Review Passwords if it was auto-generated)') 
    }
    $spec.ceipEnabled = Test-Selected (& $o '' 'Enable Customer Experience Improvement Program' 'flt_def_ceip_status_chosen')
    $spec.vcfInstanceName = $instanceName
    $model = & $o 'Scale options' 'Deployment model' 'flt_def_vcf_operations_ha_mode_chosen'; $size = & $o 'Scale options' 'Size' 'flt_def_vcf_operations_size_chosen'
    $ha = $model -notmatch 'Simple'; $sizeL = if ($size) { $size.ToLower() } else { 'small' }
    $custom = Test-Selected (& $o '' 'Customize appliance sizing during install' 'flt_def_vcf_custom_size_chosen')
    $opsSize = $sizeL; if ($custom) { $x = Get-WbValue $DN 'VCF Operations' 'Appliance Size' -Name 'flt_def_vcf_operations_custom_size_chosen' -From $F -To $T; if ($x) { $opsSize = $x.ToLower() } }
    $ops = [ordered]@{ applianceSize = $opsSize; useExistingDeployment = $false }
    if (-not $auto) { $ops.adminUserPassword = & $g '' 'Admin Password' 'VCF Operations admin password' 'input_flt_def_vcf_operations_admin_password' }
    $rootPw = if ($auto) { $null } else { & $g '' 'Primary node Root Password' 'VCF Operations root password' 'input_flt_def_vcf_operations_root_password' }
    $nodes = @([ordered]@{ hostname = (& $g '' 'Primary node FQDN' 'VCF Operations primary node FQDN' 'input_flt_def_vcf_operations_nodea_fqdn'); type = 'master' })
    if ($ha) {
        $nodes += [ordered]@{ hostname = (& $g '' 'Replica node FQDN' 'VCF Operations replica node FQDN' 'input_flt_def_vcf_operations_nodeb_fqdn'); type = 'replica' }
        $dnf = & $o '' 'Data node FQDN' 'input_flt_def_vcf_operations_nodec_fqdn'; if ($dnf -and $sizeL -ne 'small') { $nodes += [ordered]@{ hostname = $dnf; type = 'data' } }
    }
    if ($rootPw) { foreach ($n in $nodes) { $n.rootUserPassword = $rootPw } }
    $lbf = & $o 'Load Balancer' 'Load Balancer FQDN' 'input_flt_def_vcf_operations_virtual_fqdn'; if ($lbf -and $ha) { $ops.loadBalancerFqdn = $lbf }
    $ops.nodes = $nodes
    $spec.vcfOperationsSpec = $ops
    $cp = [ordered]@{ hostname = (& $g 'Cloud Proxy' 'FQDN' 'Cloud proxy FQDN' 'input_flt_def_vcf_operations_proxy_fqdn') }
    if (-not $auto) { $cp.rootUserPassword = & $g 'Cloud Proxy' 'Root Password' 'Cloud proxy root password' 'input_flt_def_vcf_operations_proxy_root_password' }
    $cps = 'small'; if ($custom) { $x = Get-WbValue $DN 'Cloud Proxy' 'Appliance Size' -Name 'flt_def_vcf_operations_proxy_custom_size_chosen' -From $F -To $T; if ($x) { $cps = $x.ToLower() } }
    $cp.applianceSize = $cps; $cp.useExistingDeployment = $false
    $spec.vcfOperationsCollectorSpec = $cp
    $spec.licenseServerSpec = [ordered]@{ hostname = (& $g 'License Server' 'FQDN' 'License server FQDN' 'input_flt_def_vcf_operations_lc_fqdn') }
    if (-not (Test-Selected (& $o '' 'Skip VCF Automation' 'flt_def_vcf_skip_vcfa_chosen'))) {
        $from = & $o 'VCF Automation' 'IPv4 address Range From' 'input_flt_def_auto_node_pool_start_ip'; $to = & $o 'VCF Automation' 'IPv4 address Range To' 'input_flt_def_auto_node_pool_end_ip'
        $pool = Expand-IPRange $from $to
        $poolRows = @('input_flt_def_auto_node_pool_start_ip', 'input_flt_def_auto_node_pool_end_ip' | ForEach-Object { Get-NamedRow $_ } | Where-Object { $_ })
        $a = [ordered]@{ ipPool = $(if ($pool -and @($pool).Count) { $pool } else { @((New-Missing -What 'VCF Automation IP range' -Where (Get-RowsPlace $poolRows "'$DN' VCF Automation"))) })
            nodePrefix          = (& $g 'VCF Automation' 'Node Prefix' 'VCF Automation node prefix' 'input_flt_def_auto_node_prefix')
            hostname            = (& $g '' 'VCF Automation FQDN' 'VCF Automation FQDN' 'input_flt_def_vra_virtual_fqdn')
            platformFqdn        = (& $g '' 'VCF services runtime FQDN' 'VCF Automation services runtime FQDN' 'input_flt_def_auto_sr_fqdn')
            internalClusterCidr = (& $g '' 'Internal Cluster CIDR IPv4' 'VCF Automation internal CIDR' 'input_flt_def_auto_cluster_cidr') 
        }
        $as = Get-WbValue $DN 'VCF Automation' 'Appliance Size' -Name 'flt_def_auto_size_chosen' -From $F -To $T; if ($as) { $a.size = $as.ToLower() }
        if (-not $auto) { $a.adminUserPassword = & $g '' 'Administrator Password' 'VCF Automation admin password' 'input_flt_def_auto_admin_password' }
        $spec.vcfAutomationSpec = $a
    }
    $netCell = Get-WbOption 'flt_custom_network_chosen' $DN 'Networking Model for Component Deployment'; $netModel = $netCell.Value
    Add-Result 'Workbook' 'Deferred components network' 'INFO' "$($netCell.Where) = '$netModel'"
    if ($netModel -match 'Dedicated') {
        $gw = & $g '' 'Gateway (CIDR notation)' 'VCF management gateway (CIDR)' 'input_flt_def_vcf_operations_az1_vcf_mgmt_gateway_cidr'
        $gi = Get-CidrInfo $gw
        $spec.vcfManagementComponentsInfrastructureSpec = [ordered]@{ xRegionNetwork = [ordered]@{
                networkName = (& $g '' 'Port group for VCF management traffic' 'Port group for VCF management traffic' 'input_flt_def_vcf_operations_az1_vcf_mgmt_pg')
                subnetMask = $(if ($gi) { $gi.MaskText } else { $gw }); gateway = $(if ($gi) { $gi.Gateway } else { $gw }) 
            } 
        }
    }
    elseif ($netModel -match 'NSX') {
        Add-Result 'Workbook' 'Deferred components network' 'FAIL' "'$netModel' is not supported in v1 (shared or dedicated management network only)"
    }
    return $spec
}
#endregion

#region ---------- Stretch spec ----------
$Script:StretchLive = @{ ClusterId = $null; Hosts = @{}; HostState = @{}; NsxUplinks = @{}; Az1Count = $null; LiveVds = @(); Connected = $false }
function Get-Az2HostRows {
    $byLabel = @{}
    foreach ($r in $Script:WB[$CM]) { if ($r.NSection.StartsWith('commission hosts') -and $r.Label -match '^Host (\d+)$') { $byLabel[[int]$Matches[1]] = $r } }
    return Get-NumberedRows 'input_mgmt_az2_host{0}_fqdn' $byLabel
}
function Build-StretchSpec {
    $sec = 'Stretch a Cluster'
    $az2Rows = @(Get-Az2HostRows)
    # Host N belongs to the ID row with note '<ESX host N ID>'; match on N, because rows can be left empty. Only the first IDs have a cell name.
    $az2 = @(); $az2Numbers = @()
    foreach ($r in $az2Rows) { $v = Get-RowValue $r; if ($v) { $az2 += $v; $az2Numbers += $r.Number } }
    if ($UseSampleValues) { $az2 = @($az2 | Select-Object -First $SampleHostCount) }
    $byNote = @{}
    foreach ($r in $Script:WB[$CM]) { if ($r.NSection -eq 'stretch a cluster' -and $r.Note -match '(?i)esx host (\d+)\s*id') { $byNote[[int]$Matches[1]] = $r } }
    $wbIds = @{}
    foreach ($r in @(Get-NumberedRows 'input_mgmt_az2_host{0}_sddc_id' $byNote -Named 4)) { $wbIds[$r.Number] = Get-RowValue $r }
    if (-not $az2) { $az2 = @((New-Missing -What 'AZ2 host FQDNs' -Where (Get-RowsPlace $az2Rows "'$CM' Commission Hosts"))) }

    $profile = Get-WbRequired $CM $sec 'NSX Host Overlay Network Profile Name' -Name 'input_mgmt_az2_host_overlay_network_profile_name' -What 'AZ2 network profile name'
    $poolName = Get-WbRequired $CM $sec 'NSX Host Overlay Network Pool Name' -Name 'input_mgmt_az2_host_overlay_network_pool_name' -What 'AZ2 TEP IP pool name'
    $uplinkProfile = Get-WbRequired $CM $sec 'NSX Host Overlay Uplink Profile Name' -Name 'input_mgmt_az2_host_overlay_uplink_profile_name' -What 'AZ2 uplink profile name'
    $vlan = ConvertTo-IntOrText (Get-WbRequired $CM $sec 'AZ2 Host Overlay VLAN ID' -Name 'input_mgmt_az2_host_overlay_vlan' -What 'AZ2 host overlay VLAN')
    $gw = Get-WbRequired $CM $sec 'AZ2 Host Overlay Default Gateway' -Name 'input_mgmt_az2_host_overlay_gateway_ip' -What 'AZ2 host overlay gateway'
    $cidr = Get-WbRequired $CM $sec 'AZ2 Host Overlay CIDR Notation' -Name 'input_mgmt_az2_host_overlay_cidr' -What 'AZ2 host overlay CIDR'
    $rs = Get-WbRequired $CM $sec 'IP Range Start' -Name 'input_mgmt_az2_host_overlay_pool_start_ip' -What 'AZ2 TEP range start'; $re = Get-WbRequired $CM $sec 'IP Range End' -Name 'input_mgmt_az2_host_overlay_pool_end_ip' -What 'AZ2 TEP range end'
    $wFqdn = Get-WbRequired $CM $sec 'Witness FQDN' -Name 'input_mgmt_witness_fqdn' -What 'Witness FQDN'
    $wCidr = Get-WbRequired $CM $sec 'Witness Subnet' -What 'Witness vSAN subnet (CIDR)'
    $wIp = Get-WbRequired $CM $sec 'Witness IP Address' -What 'Witness vSAN IP'

    $nsxSw = $switches | Where-Object { $_.Index -eq $trafficSwitch['NSX'] }
    $nsxTeam = Get-UplinkStates 'NSX' $nsxSw.Index
    $policy = $nsxTeamMap[(Get-Norm (Get-WbValue $D 'Network Traffic: NSX' 'Load Balancing' -Name 'mgmt_cl01_az1_nsx_lbt_chosen'))]; if (-not $policy) { $policy = 'LOADBALANCE_SRCID' }
    $nsxName = {
        param($vdsUplink)
        if ($Script:StretchLive.NsxUplinks.ContainsKey($vdsUplink)) { return $Script:StretchLive.NsxUplinks[$vdsUplink] }
        return ('uplink-' + ($vdsUplink -replace '\D', ''))
    }
    if ($Script:StretchLive.NsxUplinks.Count -eq 0) { Add-Result 'Stretch spec' 'NSX uplink names' 'WARN' 'not read from SDDC Manager; assumed uplinkN -> uplink-N. Check the AZ1 uplink profile in NSX Manager.' }
    $vmNics = @($switches | ForEach-Object { $sw = $_; $sw.Nics | ForEach-Object { [ordered]@{ id = $_.Vmnic; vdsName = $sw.Name; uplink = $_.Uplink } } })
    $hostSpecs = @()
    for ($i = 0; $i -lt $az2.Count; $i++) {
        $fq = $az2[$i]
        $id = $null; $wbId = if ($i -lt $az2Numbers.Count) { $wbIds[$az2Numbers[$i]] } else { $null }
        if ($Script:StretchLive.Hosts.ContainsKey("$fq".ToLower())) { $id = $Script:StretchLive.Hosts["$fq".ToLower()] }
        elseif ($Script:StretchLive.Connected) { $id = New-Missing -What "SDDC Manager host ID of $fq" -Where "SDDC Manager: $($Script:StretchLive.HostState["$fq".ToLower()])" }
        elseif ($wbId) { $id = $wbId; Add-Result 'Stretch spec' "Host ID $fq" 'INFO' 'taken from the workbook, not checked against SDDC Manager' }
        else { $id = New-Missing -What "SDDC Manager host ID of $fq" -Where 'GET /v1/hosts on SDDC Manager; commission the host and run without -Offline' }
        $hostSpecs += [ordered]@{ id = $id; hostName = $fq; hostNetworkSpec = [ordered]@{ networkProfileName = $profile; vmNics = $vmNics } }
    }
    $cid = $Script:StretchLive.ClusterId
    if (-not $cid) {
        $wbCid = Get-WbValue $CM $sec 'Management Cluster SDDC ID' -Name 'input_mgmt_cl01_cluster_sddc_id'
        if ($wbCid) { $cid = $wbCid; Add-Result 'Stretch spec' 'Cluster ID' 'INFO' 'taken from the workbook, not checked against SDDC Manager' }
        else { $cid = New-Missing -What 'SDDC Manager ID of the management cluster' -Where 'GET /v1/clusters on SDDC Manager; run without -Offline' }
    }
    # The workbook creates an NSX Edge cluster only with Centralized Connectivity; Distributed Connectivity has none.
    $vnsCell = Get-WbOption 'mgmt_vns_chosen' $CM 'NSX Network Connectivity for MGMT Workload Domain'
    $edge = $vnsCell.Value -match '^\s*Centralized'
    Add-Result 'Stretch spec' 'NSX Edge cluster' 'INFO' ("{0} = '{1}' -> isEdgeClusterConfiguredForMultiAZ {2}" -f $vnsCell.Where, $vnsCell.Value, "$edge".ToLower())
    Add-Result 'Stretch spec' 'Witness traffic' 'INFO' $(if ($SharedWitnessTraffic) { 'shared with vSAN: the hosts use their vSAN addresses. Use -SharedWitnessTraffic for the firewall overview too' } else { 'separated: the hosts use their management addresses (vmk0). Use -SharedWitnessTraffic if you do not separate it' })
    $ci = Get-CidrInfo $cidr
    $spec = [ordered]@{
        hostSpecs                           = $hostSpecs
        witnessSpec                         = [ordered]@{ vsanIp = $wIp; fqdn = $wFqdn; vsanCidr = $wCidr }
        witnessTrafficSharedWithVsanTraffic = [bool]$SharedWitnessTraffic
        networkSpec                         = [ordered]@{
            nsxClusterSpec  = [ordered]@{
                ipAddressPoolsSpec = @([ordered]@{ name = $poolName; description = 'AZ2 host TEP pool'
                        subnets = @([ordered]@{ cidr = $(if ($ci) { $ci.Subnet } else { $cidr }); gateway = $gw; ipAddressPoolRanges = @([ordered]@{ start = $rs; end = $re }) }) 
                    })
                uplinkProfiles     = @([ordered]@{ name = $uplinkProfile; teamings = @([ordered]@{ policy = $policy; activeUplinks = @($nsxTeam.Active | ForEach-Object { & $nsxName $_ }); standByUplinks = @($nsxTeam.Standby | ForEach-Object { & $nsxName $_ }) }); transportVlan = $vlan })
            }
            networkProfiles = @([ordered]@{ name = $profile; description = 'AZ2 network profile'
                    nsxtHostSwitchConfigs = @([ordered]@{ vdsName = $nsxSw.Name; uplinkProfileName = $uplinkProfile; ipAddressPoolName = $poolName
                            vdsUplinkToNsxUplink = @($nsxSw.Nics | ForEach-Object { [ordered]@{ vdsUplinkName = $_.Uplink; nsxUplinkName = (& $nsxName $_.Uplink) } }) 
                        }) 
                })
        }
        isEdgeClusterConfiguredForMultiAZ   = $edge
        deployWithoutLicenseKeys            = $true
    }
    return [pscustomobject]@{ ClusterId = $cid; Body = [ordered]@{ clusterUpdateSpec = [ordered]@{ clusterStretchSpec = $spec } }; Az2 = $az2; Witness = $wFqdn; WitnessIp = $wIp; WitnessCidr = $wCidr; Az1 = $Script:StretchLive.Az1Count; Pool = (Get-WbValue $CM 'Create Network Pool' 'Network Pool Name' -Name 'input_mgmt_az2_pool_name') }
}
#endregion

#region ---------- Live lookups ----------
$smHeaders = $null; $vcHeaders = $null; $Script:SmFailed = $false
function Get-SsoCredential { if (-not $script:Credential) { $script:Credential = Get-Credential -Message 'SSO administrator for SDDC Manager and vCenter (for example administrator@vsphere.local)' }; return $script:Credential }

function Connect-SddcManager {
    # One token for the whole run; a failed attempt is not retried.
    if ($script:smHeaders) { return $true }
    if ($Script:SmFailed) { return $false }
    if (-not $SddcManagerFqdn) { Add-Result 'SDDC Manager' 'Connect' 'MISSING' 'no SDDC Manager FQDN in the workbook; use -SddcManagerFqdn'; $Script:SmFailed = $true; return $false }
    try { $script:smHeaders = Get-VcfToken -Fqdn $SddcManagerFqdn -Cred (Get-SsoCredential); Add-Result 'SDDC Manager' "Connect $SddcManagerFqdn" 'PASS'; return $true }
    catch { Add-Result 'SDDC Manager' "Connect $SddcManagerFqdn" 'FAIL' (Get-ApiError $_); $Script:SmFailed = $true; return $false }
}
function Remove-Missing([string]$What) { foreach ($m in @($Script:Missing | Where-Object { $_.What -eq $What })) { [void]$Script:Missing.Remove($m) } }
function Wait-VcfTask {
    param([string]$Base, [string]$Id, [int]$Minutes = 90)
    $deadline = (Get-Date).AddMinutes($Minutes); $t = $null; $last = ''
    do {
        Start-Sleep -Seconds 15
        $t = Invoke-Api -Uri "$Base/v1/tasks/$Id" -Headers $smHeaders
        if ("$($t.status)" -ne $last) { Write-Host ("    task {0}: {1}" -f $t.name, $t.status) -ForegroundColor DarkGray; $last = "$($t.status)" }
    } while ("$($t.status)" -match '(?i)pending|in.?progress' -and (Get-Date) -lt $deadline)
    return $t
}

function Invoke-StretchLookups {
    if (-not (Connect-SddcManager)) { Add-Result 'Stretch spec' 'IDs' 'INFO' 'not connected; IDs come from the workbook if filled in there, otherwise they stay MISSING'; return }
    $Script:StretchLive.Connected = $true
    $base = "https://$SddcManagerFqdn"
    try {
        $domains = @((Invoke-Api -Uri "$base/v1/domains" -Headers $smHeaders).elements)
        $mgmt = $domains | Where-Object { $_.type -eq 'MANAGEMENT' } | Select-Object -First 1
        if (-not $mgmt) { Add-Result 'SDDC Manager' 'Management domain' 'FAIL' 'not found'; return }
        Add-Result 'SDDC Manager' 'Management domain' 'PASS' "$($mgmt.name) ($($mgmt.id))"
        $clusters = @((Invoke-Api -Uri "$base/v1/clusters" -Headers $smHeaders).elements | Where-Object { $_.domain.id -eq $mgmt.id })
        $wbCl = Get-WbValue $D 'vCenter' 'Cluster Name' -Name 'input_mgmt_cl01_cluster'
        $cl = $clusters | Where-Object { $_.name -eq $wbCl } | Select-Object -First 1
        if (-not $cl) { $cl = $clusters | Where-Object { $_.isDefault } | Select-Object -First 1; if ($cl -and $wbCl) { Add-Result 'SDDC Manager' 'Cluster name' 'WARN' "workbook cluster '$wbCl' not found; using default cluster '$($cl.name)'" } }
        if (-not $cl) { Add-Result 'SDDC Manager' 'Management cluster' 'FAIL' 'not found'; return }
        $cl = Invoke-Api -Uri "$base/v1/clusters/$($cl.id)" -Headers $smHeaders
        $Script:StretchLive.ClusterId = $cl.id
        $Script:StretchLive.Az1Count = @($cl.hosts).Count
        Add-Result 'SDDC Manager' 'Management cluster' 'PASS' "$($cl.name) id $($cl.id), $(@($cl.hosts).Count) hosts"
        if ($cl.isStretched) { Add-Result 'Prerequisites' 'Cluster not yet stretched' 'FAIL' "$($cl.name) is already stretched" } else { Add-Result 'Prerequisites' 'Cluster not yet stretched' 'PASS' }
        if ("$($cl.primaryDatastoreType)" -match 'VSAN') { Add-Result 'Prerequisites' 'Principal storage is vSAN' 'PASS' "$($cl.primaryDatastoreType)" } else { Add-Result 'Prerequisites' 'Principal storage is vSAN' 'FAIL' "$($cl.primaryDatastoreType)" }
        if ($cl.PSObject.Properties['vdsSpecs'] -and $cl.vdsSpecs) {
            $live = @($cl.vdsSpecs | ForEach-Object { $_.name })
            $Script:StretchLive.LiveVds = $live
            foreach ($sw in $switches) {
                if ($live -contains $sw.Name) { Add-Result 'Prerequisites' "VDS $($sw.Name)" 'PASS' 'exists on the cluster' } else { Add-Result 'Prerequisites' "VDS $($sw.Name)" 'FAIL' "not on the cluster (cluster has: $($live -join ', '))" }
            }
            $nsxVds = $cl.vdsSpecs | Where-Object { $_.name -eq ($switches | Where-Object { $_.Index -eq $trafficSwitch['NSX'] }).Name } | Select-Object -First 1
            if ($nsxVds -and $nsxVds.PSObject.Properties['vdsUplinkToNsxUplink'] -and $nsxVds.vdsUplinkToNsxUplink) {
                foreach ($m in $nsxVds.vdsUplinkToNsxUplink) { $Script:StretchLive.NsxUplinks[$m.vdsUplinkName] = $m.nsxUplinkName }
                Add-Result 'SDDC Manager' 'NSX uplink names' 'PASS' (($nsxVds.vdsUplinkToNsxUplink | ForEach-Object { "$($_.vdsUplinkName)->$($_.nsxUplinkName)" }) -join ', ')
            }
            else { Add-Result 'SDDC Manager' 'NSX uplink names' 'MISSING' 'SDDC Manager did not return vdsUplinkToNsxUplink for the NSX switch' }
        }
        else { Add-Result 'SDDC Manager' 'Cluster switches' 'MISSING' 'SDDC Manager did not return vdsSpecs for the cluster' }

        # AZ2 hosts
        $az2Rows = @($Script:WB[$CM] | Where-Object { (Get-Norm $_.Section).StartsWith('commission hosts') -and $_.Label -match '^Host \d+$' })
        $az2 = @($az2Rows | ForEach-Object { Get-RowValue $_ } | Where-Object { $_ }); if ($UseSampleValues) { $az2 = @($az2 | Select-Object -First $SampleHostCount) }
        $free = @((Invoke-Api -Uri "$base/v1/hosts?status=UNASSIGNED_USEABLE" -Headers $smHeaders).elements)
        $wbPool = Get-WbValue $CM 'Commission Hosts' 'Network Pool Name'; if (-not $wbPool) { $wbPool = Get-WbValue $CM 'Create Network Pool' 'Network Pool Name' -Name 'input_mgmt_az2_pool_name' }
        if ($wbPool) {
            try {
                $pools = @((Invoke-Api -Uri "$base/v1/network-pools" -Headers $smHeaders).elements)
                if ($pools | Where-Object { $_.name -eq $wbPool }) { Add-Result 'Prerequisites' "AZ2 network pool $wbPool" 'PASS' 'exists in SDDC Manager' }
                else { Add-Result 'Prerequisites' "AZ2 network pool $wbPool" 'FAIL' "not in SDDC Manager (has: $((@($pools) | ForEach-Object { $_.name }) -join ', '))" }
            }
            catch { Add-Result 'Prerequisites' "AZ2 network pool $wbPool" 'FAIL' (Get-ApiError $_) }
        }
        else { Add-Result 'Prerequisites' 'AZ2 network pool' 'MISSING' "no network pool name under Commission Hosts or Create Network Pool on '$CM'" }
        foreach ($fq in $az2) {
            $h = $free | Where-Object { $_.fqdn -ieq $fq } | Select-Object -First 1
            if ($h) {
                $Script:StretchLive.Hosts["$fq".ToLower()] = $h.id
                $extra = @()
                if ($h.PSObject.Properties['networkpool'] -and $h.networkpool) { $extra += "pool $($h.networkpool.name)"; if ($wbPool -and $h.networkpool.name -ne $wbPool) { Add-Result 'Prerequisites' "Network pool of $fq" 'WARN' "'$($h.networkpool.name)', workbook says '$wbPool'" } }
                if ($h.PSObject.Properties['compatibleStorageType'] -and $h.compatibleStorageType) { $extra += "storage $($h.compatibleStorageType)" }
                Add-Result 'Prerequisites' "Commissioned $fq" 'PASS' ("id $($h.id); " + ($extra -join ', '))
            }
            else {
                $state = 'not commissioned in SDDC Manager'
                try { $any = @((Invoke-Api -Uri "$base/v1/hosts?fqdn=$fq" -Headers $smHeaders).elements) | Select-Object -First 1; if ($any) { $state = "commissioned but status is $($any.status)" } } catch { }
                $Script:StretchLive.HostState["$fq".ToLower()] = $state
                Add-Result 'Prerequisites' "Commissioned $fq" 'FAIL' $state
            }
        }
        if ($Script:StretchLive.Az1Count -and $az2.Count -ne $Script:StretchLive.Az1Count) { Add-Result 'Prerequisites' 'Equal hosts per zone' 'FAIL' "AZ1 has $($Script:StretchLive.Az1Count), workbook lists $($az2.Count) AZ2 hosts" } else { Add-Result 'Prerequisites' 'Equal hosts per zone' 'PASS' "$($az2.Count) per zone" }
        $wl = @($domains | Where-Object { $_.type -ne 'MANAGEMENT' })
        if ($wl) { Add-Result 'SDDC Manager' 'Workload domains' 'INFO' (($wl | ForEach-Object { $_.name }) -join ', ') }
    }
    catch { Add-Result 'SDDC Manager' 'Lookup' 'FAIL' (Get-ApiError $_) }
}

function Invoke-VCenterChecks {
    param([string[]]$PortGroups, [string]$WitnessFqdn, [string]$ClusterName)
    if (-not $VCenterFqdn) { Add-Result 'vCenter' 'Connect' 'MISSING' 'no vCenter FQDN in the workbook; use -VCenterFqdn'; return }
    try { $script:vcHeaders = Get-VcSession -Fqdn $VCenterFqdn -Cred (Get-SsoCredential); Add-Result 'vCenter' "Connect $VCenterFqdn" 'PASS' }
    catch { Add-Result 'vCenter' "Connect $VCenterFqdn" 'FAIL' (Get-ApiError $_); return }
    $base = "https://$VCenterFqdn/api/vcenter"
    if ($ClusterName -and -not (Test-Missing $ClusterName)) {
        try { $c = @(Invoke-Api -Uri "$base/cluster?names=$([uri]::EscapeDataString($ClusterName))" -Headers $vcHeaders); if ($c) { Add-Result 'vCenter' "Cluster $ClusterName" 'PASS' "$($c[0].cluster)" } else { Add-Result 'vCenter' "Cluster $ClusterName" 'FAIL' 'not found' } } catch { Add-Result 'vCenter' "Cluster $ClusterName" 'FAIL' (Get-ApiError $_) }
    }
    foreach ($pg in @($PortGroups | Where-Object { $_ -and -not (Test-Missing $_) })) {
        try { $n = @(Invoke-Api -Uri "$base/network?names=$([uri]::EscapeDataString($pg))" -Headers $vcHeaders); if ($n) { Add-Result 'Prerequisites' "Port group $pg" 'PASS' "$($n[0].type)" } else { Add-Result 'Prerequisites' "Port group $pg" 'FAIL' 'does not exist in vCenter' } } catch { Add-Result 'Prerequisites' "Port group $pg" 'FAIL' (Get-ApiError $_) }
    }
    if ($WitnessFqdn -and -not (Test-Missing $WitnessFqdn)) {
        try {
            $h = @(Invoke-Api -Uri "$base/host?names=$([uri]::EscapeDataString($WitnessFqdn))" -Headers $vcHeaders)
            if (-not $h) { $short = ($WitnessFqdn -split '\.')[0]; $h = @(Invoke-Api -Uri "$base/host?names=$([uri]::EscapeDataString($short))" -Headers $vcHeaders) }
            if ($h) { Add-Result 'Prerequisites' "Witness host in vCenter" 'PASS' "$($h[0].name), $($h[0].connection_state)" } else { Add-Result 'Prerequisites' 'Witness host in vCenter' 'WARN' "$WitnessFqdn is not registered in $VCenterFqdn (the workbook lists 'Register vSAN Witness Host' as a step)" }
        }
        catch { Add-Result 'Prerequisites' 'Witness host in vCenter' 'FAIL' (Get-ApiError $_) }
    }
    try { $null = Invoke-Api -Uri "https://$VCenterFqdn/api/session" -Method DELETE -Headers $vcHeaders } catch { }
}

function Set-Thumbprint {
    param($Object, [string]$Property, [string]$Target, [string]$Area)
    if (-not $Target -or (Test-Missing $Target)) { return }
    try {
        $tp = Get-TlsThumbprint $Target
        $Object[$Property] = $tp
        Remove-Missing "SSL thumbprint of $Target"
        Add-Result $Area "Thumbprint $Target" 'PASS' $tp
    }
    catch { Add-Result $Area "Thumbprint $Target" 'FAIL' "not reachable on 443: $($_.Exception.GetBaseException().Message)" }
}
#endregion

#region ---------- Commissioning ----------
function Get-CommissionStorageType {
    $st = Get-WbValue $CM 'Commission Hosts' 'Storage Type'; $vt = Get-WbValue $CM 'Commission Hosts' 'vSAN Type'; $esa = Get-WbValue $CM 'Commission Hosts' 'vSAN ESA'
    if ("$st" -match '^vSAN') {
        if ($vt -match 'Max') { return 'VSAN_MAX' }
        if ($vt -match 'Compute|Remote') { return 'VSAN_REMOTE' }
        if (Test-Selected $esa) { return 'VSAN_ESA' }
        return 'VSAN'
    }
    if ("$st" -match 'NFS') { if ("$st" -match '4\.?1') { return 'NFS41' }; return 'NFS' }
    if ("$st" -match 'vVol') { return 'VVOL' }
    if ("$st" -match 'FC|Fibre') { return 'VMFS_FC' }
    return $null
}

function Invoke-Commission {
    $A = 'Commission'
    $out = [pscustomobject]@{ Spec = @(); Pool = $null; PoolName = $null; PoolCreated = $false; Validated = $false; Committed = $false; TaskId = $null }
    # Hosts, credentials, storage type and network pool from 'Configure Management Domain'
    $az2Rows = @(Get-Az2HostRows)
    $fq = @($az2Rows | ForEach-Object { Get-RowValue $_ } | Where-Object { $_ })
    if ($UseSampleValues) { $fq = @($fq | Select-Object -First $SampleHostCount) }
    if (-not $fq) { $fq = @((New-Missing -What 'Hosts to commission' -Where (Get-RowsPlace $az2Rows "'$CM' Commission Hosts"))) }
    $storage = Get-CommissionStorageType
    if (-not $storage) { $storage = New-Missing -What 'Storage type for commissioning' -Where (Get-WbPlace $CM 'Commission Hosts' 'Storage Type') }
    $poolRow = Find-WbRow $CM 'Create Network Pool' 'Network Pool Name' -Name 'input_mgmt_az2_pool_name'
    $poolName = Get-WbValue $CM 'Commission Hosts' 'Network Pool Name'
    if (-not $poolName) { $poolName = Get-RowValue $poolRow }
    if (-not $poolName) { $poolName = New-Missing -What 'Network pool name' -Where $(if ($poolRow) { "'$($poolRow.Sheet)'!$($poolRow.Cell)" } else { "'$CM' Create Network Pool" }) }
    $out.PoolName = $poolName
    $user = 'root'; $pw = $null
    if ($EsxCredential) { $user = $EsxCredential.UserName; $pw = $EsxCredential.GetNetworkCredential().Password }
    else {
        $u = Get-WbValue $CM 'Commission Hosts' 'User Name'; if ($u) { $user = $u }
        $pw = Get-WbValue $CM 'Commission Hosts' 'Password'
        if (-not $pw -and -not $Offline) { $c = Get-Credential -UserName $user -Message 'Root credentials of the hosts to commission'; if ($c) { $user = $c.UserName; $pw = $c.GetNetworkCredential().Password } }
    }
    if (-not $pw) { $pw = New-Missing -What 'ESX password for commissioning' -Where "$(Get-WbPlace $CM 'Commission Hosts' 'Password') or -EsxCredential" }

    # Network pool definition (used only when the pool does not exist yet)
    if ($poolRow) {
        # Labels count only up to the next step in the workbook
        $F = $poolRow.Row; $T = Find-HeaderRow $CM 'Commission Hosts' -After $F; if (-not $T) { $T = [int]::MaxValue }
        $netDef = {
            param($sec, $type, $net)
            $g = { param($lab, $what, $name) Get-WbRequired $CM $sec $lab -Name "input_mgmt_az2_${net}_$name" -What "Network pool, $sec $what" -From $F -To $T }
            [ordered]@{ type = $type; vlanId = (ConvertTo-IntOrText (& $g 'VLAN ID' 'VLAN ID' 'vlan')); mtu = (ConvertTo-IntOrText (& $g 'MTU' 'MTU' 'mtu'))
                subnet = (& $g 'Network' 'network address' 'network'); mask = (& $g 'Subnet Mask' 'subnet mask' 'mask'); gateway = (& $g 'Default Gateway' 'gateway' 'gateway_ip')
                ipPools = @([ordered]@{ start = (& $g 'IP Range Start' 'range start' 'pool_start_ip'); end = (& $g 'IP Range End' 'range end' 'pool_end_ip') }) 
            }
        }
        $nets = @(& $netDef 'vMotion Network' 'VMOTION' 'vmotion')
        if ("$storage" -match '^VSAN') { $nets += & $netDef 'vSAN Network' 'VSAN' 'vsan' }
        if ("$storage" -match '^NFS') { $nets += & $netDef 'NFS Network' 'NFS' 'secondary_storage' }
        $out.Pool = [ordered]@{ name = $poolName; networks = $nets }
        $poolType = Get-WbValue $CM 'Create Network Pool' 'VCF Network Pool Type' -Name 'mgmt_az2_reuse_vcf_networkpool_chosen'
        if ($poolType -and $poolType -notmatch 'new') { Add-Result $A 'Network pool' 'INFO' "workbook: '$poolType'; the pool must already exist" ; $out.Pool = $null }
    }

    $poolIdMissing = "ID of network pool '$poolName'"
    $out.Spec = @($fq | ForEach-Object {
            $tp = if (Test-Missing $_) { 'MISSING: SSL thumbprint (host FQDN missing)' } else { New-Missing -What "SSL thumbprint of $_" -Where 'read from the host by this script; run without -Offline' }
            [ordered]@{ fqdn = $_; username = $user; password = $pw; storageType = $storage
                networkPoolId = (New-Missing -What $poolIdMissing -Where 'GET /v1/network-pools on SDDC Manager; run without -Offline (with -Commit the pool is created if it does not exist)')
                networkPoolName = $poolName; sslThumbprint = $tp 
            } })
    Add-Result $A 'Hosts' 'INFO' ("{0} host(s), storage type {1}, network pool {2}" -f @($fq).Count, $storage, $poolName)
    if ($Offline) { Add-Result $A 'Live steps' 'SKIP' '-Offline: no thumbprints, pool lookup, validation or commissioning'; return $out }

    foreach ($h in $out.Spec) { if (-not (Test-Missing $h.fqdn)) { Test-DnsRecord -Fqdn $h.fqdn -Area $A; Set-Thumbprint -Object $h -Property 'sslThumbprint' -Target $h.fqdn -Area $A } }
    if (-not (Connect-SddcManager)) { return $out }
    $base = "https://$SddcManagerFqdn"

    # Network pool: look it up, or create it with -Commit
    $setPool = { param($id) foreach ($h in $out.Spec) { $h.networkPoolId = $id }; Remove-Missing $poolIdMissing }
    try {
        $pools = @((Invoke-Api -Uri "$base/v1/network-pools" -Headers $smHeaders).elements)
        $found = $pools | Where-Object { $_.name -eq $poolName } | Select-Object -First 1
        if ($found) {
            & $setPool $found.id
            Add-Result $A "Network pool $poolName" 'PASS' "exists, id $($found.id)"
            if ($out.Pool) {
                foreach ($n in $out.Pool.networks) {
                    $live = @($found.networks) | Where-Object { $_.type -eq $n.type } | Select-Object -First 1
                    if (-not $live) { Add-Result $A "Network pool $($n.type)" 'WARN' 'the pool in SDDC Manager has no such network' }
                    elseif ("$($live.vlanId)" -ne "$($n.vlanId)" -or "$($live.subnet)" -ne "$($n.subnet)") { Add-Result $A "Network pool $($n.type)" 'WARN' "SDDC Manager has VLAN $($live.vlanId), $($live.subnet); the workbook says VLAN $($n.vlanId), $($n.subnet)" }
                    else { Add-Result $A "Network pool $($n.type)" 'PASS' "VLAN $($n.vlanId), $($n.subnet)" }
                }
            }
        }
        elseif (-not $out.Pool -or (ConvertTo-SpecJson $out.Pool) -match '"MISSING:') {
            Add-Result $A "Network pool $poolName" 'FAIL' 'not in SDDC Manager, and the workbook has no complete pool definition to create it from'
        }
        elseif (-not $Commit) {
            Add-Result $A "Network pool $poolName" 'WARN' 'not in SDDC Manager yet; run with -Commit to create it from the workbook. Host validation needs the pool.'
        }
        elseif ($Script:Cmdlet.ShouldProcess("SDDC Manager $SddcManagerFqdn", "Create network pool '$poolName'")) {
            $np = Invoke-Api -Uri "$base/v1/network-pools" -Method POST -Headers $smHeaders -Body (ConvertTo-SpecJson $out.Pool)
            $id = if ($np -and $np.PSObject.Properties['id']) { $np.id } else { (@((Invoke-Api -Uri "$base/v1/network-pools" -Headers $smHeaders).elements) | Where-Object { $_.name -eq $poolName } | Select-Object -First 1).id }
            if ($id) { & $setPool $id; $out.PoolCreated = $true; Add-Result $A "Network pool $poolName" 'PASS' "created, id $id" }
            else { Add-Result $A "Network pool $poolName" 'FAIL' 'created, but its ID could not be read back' }
        }
        else { Add-Result $A "Network pool $poolName" 'SKIP' 'not created' }
    }
    catch { Add-Result $A "Network pool $poolName" 'FAIL' (Get-ApiError $_) }

    # Leave out hosts that SDDC Manager already knows
    $todo = @()
    foreach ($h in $out.Spec) {
        if (Test-Missing $h.fqdn) { continue }
        $ex = $null
        try { $ex = @((Invoke-Api -Uri "$base/v1/hosts?fqdn=$($h.fqdn)" -Headers $smHeaders).elements) | Where-Object { $_.fqdn -ieq $h.fqdn } | Select-Object -First 1 } catch { }
        if ($ex) { Add-Result $A "Host $($h.fqdn)" 'INFO' "already in SDDC Manager (status $($ex.status)); left out" } else { $todo += $h }
    }
    if (-not $todo) { Add-Result $A 'Hosts to commission' 'INFO' 'none left'; return $out }
    $body = ConvertTo-SpecJson @($todo)
    if ($body -match '"MISSING:') { Add-Result $A 'Validation' 'SKIP' 'the commissioning spec still has MISSING values (network pool ID, thumbprints or password)'; return $out }

    # Validate (always), commission (only with -Commit and confirmation)
    try {
        $v = Invoke-Api -Uri "$base/v1/hosts/validations" -Method POST -Headers $smHeaders -Body $body
        if ($v.executionStatus -eq 'IN_PROGRESS') { $v = Wait-Validation -Uri "$base/v1/hosts/validations/$($v.id)" -Headers $smHeaders -Area $A }
        Write-ValidationChecks $v $A
    }
    catch { Add-Result $A 'Validation' 'FAIL' (Get-ApiError $_); return $out }
    if ($v.resultStatus -ne 'SUCCEEDED') { if ($Commit) { Add-Result $A 'Commission' 'SKIP' 'validation did not succeed; nothing was commissioned' }; return $out }
    $out.Validated = $true
    if (-not $Commit) { Add-Result $A 'Commission' 'INFO' "validation passed; run again with -Commit to commission $(@($todo).Count) host(s)"; return $out }
    $names = (@($todo) | ForEach-Object { $_.fqdn }) -join ', '
    if (-not $Script:Cmdlet.ShouldProcess("SDDC Manager $SddcManagerFqdn ($names)", "Commission $(@($todo).Count) host(s)")) { Add-Result $A 'Commission' 'SKIP' 'not commissioned'; return $out }
    try {
        $t = Invoke-Api -Uri "$base/v1/hosts" -Method POST -Headers $smHeaders -Body $body
        $out.TaskId = $t.id
        Add-Result $A 'Commission task' 'INFO' "started, task $($t.id)"
        $t = Wait-VcfTask -Base $base -Id $t.id
        if ("$($t.status)" -match '(?i)success') { $out.Committed = $true; Add-Result $A 'Commission task' 'PASS' "$($t.status): $names" }
        else {
            $err = @($t.errors | ForEach-Object { $_.message }) -join '; '
            Add-Result $A 'Commission task' 'FAIL' ("{0}{1}. Check task {2} in SDDC Manager." -f $t.status, $(if ($err) { ": $err" } else { '' }), $t.id)
        }
    }
    catch { Add-Result $A 'Commission' 'FAIL' (Get-ApiError $_) }
    return $out
}
#endregion

#region ---------- Static checks ----------
function Test-InstallerSpec($Spec) {
    $A = 'Checks'
    if ("$($Spec.sddcId)" -notmatch '^[A-Za-z0-9-]{3,20}$' -and -not (Test-Missing $Spec.sddcId)) { Add-Result $A 'sddcId' 'FAIL' "'$($Spec.sddcId)' must be 3-20 letters, digits or hyphens" }
    if ($Spec.Contains('hostSpecs')) {
        $n = @($Spec.hostSpecs | Where-Object { -not (Test-Missing $_.hostname) }).Count
        if ($n -eq 0) { }
        elseif ($n -lt 3) { Add-Result $A 'ESX host count' 'FAIL' "$n hosts; a vSAN management cluster needs at least 3" } elseif ($n -lt 4) { Add-Result $A 'ESX host count' 'WARN' '3 hosts; 4 are recommended' } else { Add-Result $A 'ESX host count' 'PASS' "$n hosts" }
        foreach ($net in @($Spec.networkSpecs)) {
            $info = Get-CidrInfo ("{0}/{1}" -f $net.gateway, ("$($net.subnet)" -replace '^.*/', ''))
            if ($net.Contains('includeIpAddressRanges')) {
                $r = $net.includeIpAddressRanges[0]; $sz = Get-RangeSize $r.startIpAddress $r.endIpAddress
                if ((Test-Missing $r.startIpAddress) -or (Test-Missing $r.endIpAddress)) { }
                elseif (-not $sz) { Add-Result $A "$($net.networkType) range" 'FAIL' 'not a valid IP range' }
                elseif ($sz -lt $n) { Add-Result $A "$($net.networkType) range" 'FAIL' "$sz addresses for $n hosts" }
                elseif (-not (Test-InCidr $r.startIpAddress $info) -or -not (Test-InCidr $r.endIpAddress $info)) { Add-Result $A "$($net.networkType) range" 'FAIL' "outside $($net.subnet)" }
                else { Add-Result $A "$($net.networkType) range" 'PASS' "$sz addresses" }
            }
            if ((Test-Missing $net.vlanId)) { }
            elseif ($net.vlanId -isnot [int] -or $net.vlanId -lt 0 -or $net.vlanId -gt 4094) { Add-Result $A "$($net.networkType) VLAN" 'FAIL' "'$($net.vlanId)'" }
        }
        if ($Spec.nsxtSpec.Contains('ipAddressPoolSpec')) {
            $s = $Spec.nsxtSpec.ipAddressPoolSpec.subnets[0]; $r = $s.ipAddressPoolRanges[0]; $sz = Get-RangeSize $r.start $r.end
            $act = @($Spec.dvsSpecs | Where-Object { $_.Contains('nsxTeamings') } | ForEach-Object { $_.nsxTeamings[0].activeUplinks })[0]
            $need = [Math]::Max(1, $n) * [Math]::Max(1, @($act).Count)
            if ((Test-Missing $r.start) -or (Test-Missing $r.end)) { }
            elseif ($sz -lt $need) { Add-Result $A 'TEP range' 'FAIL' "$sz addresses; $n hosts need $need" } elseif (-not (Test-InCidr $r.start (Get-CidrInfo $s.cidr)) -or -not (Test-InCidr $r.end (Get-CidrInfo $s.cidr))) { Add-Result $A 'TEP range' 'FAIL' "outside $($s.cidr)" } else { Add-Result $A 'TEP range' 'PASS' "$sz addresses" }
        }
        $vmnics = @($Spec.dvsSpecs | ForEach-Object { $_.vmnicsToUplinks } | ForEach-Object { $_.id })
        $dup = $vmnics | Group-Object | Where-Object { $_.Count -gt 1 }
        if ($dup) { Add-Result $A 'vmnic mapping' 'FAIL' ("used twice: " + (($dup | ForEach-Object { $_.Name }) -join ', ')) }
    }
    if ($Spec.Contains('vspClusterSpec')) {
        $r = $Spec.vspClusterSpec.ipv4Pool.ipRange; $sz = Get-RangeSize $r.startIpAddress $r.endIpAddress
        if ((Test-Missing $r.startIpAddress) -or (Test-Missing $r.endIpAddress)) { }
        elseif ($sz -lt 12) { Add-Result $A 'VCF management services range' 'WARN' "$sz addresses; the workbook asks for at least 12" } else { Add-Result $A 'VCF management services range' 'PASS' "$sz addresses" }
    }
    if ($Spec.Contains('vcfAutomationSpec')) {
        $c = @($Spec.vcfAutomationSpec.ipPool | Where-Object { -not (Test-Missing $_) }).Count
        if ($c -eq 0) { }
        elseif ($c -lt 5) { Add-Result $A 'VCF Automation IPs' 'FAIL' "$c addresses; 5 are needed (4 nodes + 1 for upgrades)" } else { Add-Result $A 'VCF Automation IPs' 'PASS' "$c addresses" }
        if (-not (Test-Missing $Spec.vcfAutomationSpec.nodePrefix) -and "$($Spec.vcfAutomationSpec.nodePrefix)" -notmatch '^[a-z0-9]([a-z0-9-]*[a-z0-9])?$') { Add-Result $A 'VCF Automation node prefix' 'FAIL' 'lower-case letters, digits and hyphens only' }
    }
    $pwRules = @(@('vcenterSpec', 'rootVcenterPassword', 15, 20), @('sddcManagerSpec', 'rootPassword', 15, 0), @('sddcManagerSpec', 'sshPassword', 15, 0), @('sddcManagerSpec', 'localUserPassword', 15, 0), @('nsxtSpec', 'nsxtAdminPassword', 12, 0), @('vspClusterSpec', 'systemUserPassword', 15, 0))
    foreach ($r in $pwRules) {
        if ($Spec.Contains($r[0]) -and $Spec[$r[0]].Contains($r[1])) {
            $v = "$($Spec[$r[0]][$r[1]])"; if (Test-Missing $v) { continue }
            if ($v.Length -lt $r[2] -or ($r[3] -and $v.Length -gt $r[3])) { Add-Result $A "$($r[0]).$($r[1])" 'FAIL' ("length {0}; must be {1}" -f $v.Length, $(if ($r[3]) { "$($r[2])-$($r[3])" } else { "at least $($r[2])" })) }
        }
    }
}
function Get-AllFqdns($Spec) {
    $list = New-Object System.Collections.Generic.List[string]
    $walk = $null
    $walk = { param($o) if ($o -is [System.Collections.IDictionary]) { foreach ($k in $o.Keys) { $v = $o[$k]; if ($v -is [string] -and $k -match '(?i)hostname$|fqdn$|^vcenterHostname$' -and (Test-Fqdn $v)) { $list.Add($v) } else { & $walk $v } } } elseif ($o -is [System.Collections.IEnumerable] -and $o -isnot [string]) { foreach ($x in $o) { & $walk $x } } }
    & $walk $Spec
    return @($list | Select-Object -Unique)
}
function Get-WorkbookIpTable {
    # The workbook's FQDN / IP tables on 'Deploy Management Domain': label = FQDN (formula), value = IP.
    $map = @{}
    foreach ($r in $Script:WB[$D]) {
        $ip = if ($r.Value) { $r.Value } elseif ($UseSampleValues) { $r.Sample } else { $null }
        if ((Test-Fqdn $r.Label) -and (ConvertTo-IPNumber $ip)) { $map[$r.Label.ToLower()] = $ip }
    }
    return $map
}
#endregion

#region ---------- Main ----------
$installer = $null; $installerFile = $null; $installerJson = $null
if ($doInstaller) {
    Write-Step "Building the installer spec ($DeploymentOption)"
    $installer = if ($DeploymentOption -eq 'DeferredComponents') { Build-DeferredSpec } else { Build-InstallerSpec }
    if (-not $Offline) {
        Write-Step 'Installer spec: SSL thumbprints'
        if ($installer.Contains('hostSpecs')) { foreach ($h in $installer.hostSpecs) { Set-Thumbprint -Object $h -Property 'sslThumbprint' -Target $h.hostname -Area 'ESX hosts' } }
        if ($DeploymentOption -eq 'NewInstance' -and $installer.Contains('vcfOperationsSpec')) { $n = $installer.vcfOperationsSpec.nodes[0]; Set-Thumbprint -Object $n -Property 'sslThumbprint' -Target $n.hostname -Area 'VCF Operations' }
        if ($DeploymentOption -eq 'DeferredComponents') {
            Set-Thumbprint -Object $installer.vcenterSpec -Property 'sslThumbprint' -Target $installer.vcenterSpec.vcenterHostname -Area 'vCenter'
            Set-Thumbprint -Object $installer.sddcManagerSpec -Property 'sslThumbprint' -Target $installer.sddcManagerSpec.hostname -Area 'SDDC Manager'
        }
        Write-Step 'Installer spec: DNS records'
        $ipTable = Get-WorkbookIpTable
        foreach ($f in (Get-AllFqdns $installer)) { Test-DnsRecord -Fqdn $f -ExpectedIp $ipTable[$f.ToLower()] }
        if ($DeploymentOption -eq 'DeferredComponents') {
            Write-Step 'Installer spec: vCenter'
            $pg = if ($installer.Contains('vcfManagementComponentsInfrastructureSpec')) { $installer.vcfManagementComponentsInfrastructureSpec.xRegionNetwork.networkName } else { $null }
            Invoke-VCenterChecks -PortGroups @($pg) -ClusterName (Get-WbValue $D 'vCenter' 'Cluster Name' -Name 'input_mgmt_cl01_cluster')
        }
    }
}
if ($Offline) { Add-Result 'Live checks' 'Thumbprints, DNS, SDDC Manager, vCenter' 'SKIP' '-Offline' }

$commissionOut = $null
if ($doCommission) {
    Write-Step ('Commissioning hosts' + $(if ($Commit) { ' (-Commit)' } else { ' (build and validate only)' }))
    $commissionOut = Invoke-Commission
}

$stretchOut = $null
if ($doStretch) {
    if (-not $Offline) {
        Write-Step 'Stretch: SDDC Manager lookups and prerequisites'
        Invoke-StretchLookups
    }
    Write-Step 'Building the stretch spec'
    $stretchOut = Build-StretchSpec
    if (-not $Offline) {
        Write-Step 'Stretch: vCenter and witness checks'
        Test-DnsRecord -Fqdn $stretchOut.Witness -Area 'Witness'
        if (-not (Test-Missing $stretchOut.Witness)) { try { $null = Get-TlsThumbprint $stretchOut.Witness; Add-Result 'Witness' "Reachable $($stretchOut.Witness)" 'PASS' 'TCP 443' } catch { Add-Result 'Witness' "Reachable $($stretchOut.Witness)" 'FAIL' $_.Exception.GetBaseException().Message } }
        Invoke-VCenterChecks -WitnessFqdn $stretchOut.Witness -ClusterName (Get-WbValue $D 'vCenter' 'Cluster Name' -Name 'input_mgmt_cl01_cluster')
    }
    if (-not (Test-Missing $stretchOut.WitnessIp) -and -not (Test-Missing $stretchOut.WitnessCidr) -and -not (Test-InCidr $stretchOut.WitnessIp (Get-CidrInfo $stretchOut.WitnessCidr))) { Add-Result 'Checks' 'Witness vSAN IP' 'WARN' "$($stretchOut.WitnessIp) is not inside $($stretchOut.WitnessCidr)" }
}

if ($installer) { Write-Step 'Checking the installer spec'; Test-InstallerSpec $installer }

# Write files
$utf8 = New-Object Text.UTF8Encoding($false)
$OutputFolder = $ExecutionContext.SessionState.Path.GetUnresolvedProviderPathFromPSPath($OutputFolder)
$prefix = if ($sddcId -and -not (Test-Missing $sddcId)) { $sddcId } else { 'vcf' }
$prefix = $prefix -replace '[^A-Za-z0-9_.-]', '_'
$baseFolder = $OutputFolder
if (-not $Overwrite) {
    # A new folder for every run, so earlier files are never overwritten (-2, -3, ... for runs in the same second)
    $runName = '{0}-{1}' -f $prefix, [datetime]::Now.ToString('yyyyMMdd-HHmmss', [Globalization.CultureInfo]::InvariantCulture)
    $OutputFolder = Join-Path $baseFolder $runName
    for ($i = 2; Test-Path -LiteralPath $OutputFolder; $i++) { $OutputFolder = Join-Path $baseFolder "$runName-$i" }
}
if (-not (Test-Path -LiteralPath $OutputFolder)) { New-Item -ItemType Directory -Path $OutputFolder -WhatIf:$false -Confirm:$false | Out-Null }
$redact = { param($json) [regex]::Replace($json, '("[A-Za-z]*[Pp]assword"\s*:\s*)"(?:[^"\\]|\\.)*"', '$1"<REDACTED>"') }
$written = New-Object System.Collections.Generic.List[string]
$writeSpec = {
    param([string]$Name, [string]$Json)
    $f = Join-Path $OutputFolder $Name
    [IO.File]::WriteAllText($f, $Json, $utf8); $written.Add($f)
    if ($RedactPasswords -and $Json -match '"[A-Za-z]*[Pp]assword"\s*:') { $r = $f -replace '\.json$', '.redacted.json'; [IO.File]::WriteAllText($r, (& $redact $Json), $utf8); $written.Add($r) }
    return $f
}
if ($installer) {
    $tag = @{ NewFleet = 'new-fleet'; NewInstance = 'new-instance'; DeferredComponents = 'deferred-components' }[$DeploymentOption]
    $installerJson = ConvertTo-SpecJson $installer
    $installerFile = & $writeSpec "$prefix-installer-$tag.json" $installerJson
}
$commissionFile = $null; $poolFile = $null
if ($commissionOut) {
    $commissionFile = & $writeSpec "$prefix-commission-hosts.json" (ConvertTo-SpecJson @($commissionOut.Spec))
    if ($commissionOut.Pool) { $poolFile = & $writeSpec "$prefix-network-pool.json" (ConvertTo-SpecJson $commissionOut.Pool) }
}
$stretchFile = $null
if ($stretchOut) { $stretchFile = & $writeSpec "$prefix-stretch-cluster.json" (ConvertTo-SpecJson $stretchOut.Body) }

# Validations (the installer and stretch specs are never deployed by this script)
if ($ValidateInstallerSpec -and $installer) {
    Write-Step 'Validating the installer spec on the VCF Installer'
    if (-not $InstallerFqdn) { Add-Result 'VCF Installer' 'Validation' 'SKIP' 'needs -InstallerFqdn' }
    elseif ($installerJson -match '"MISSING:') { Add-Result 'VCF Installer' 'Validation' 'SKIP' 'the installer spec still has MISSING values; fill them in first' }
    else {
        try {
            if (-not $InstallerCredential) { $InstallerCredential = Get-Credential -Message 'VCF Installer (admin@local)' }
            $ih = Get-VcfToken -Fqdn $InstallerFqdn -Cred $InstallerCredential
            $v = Invoke-Api -Uri "https://$InstallerFqdn/v1/sddcs/validations" -Method POST -Headers $ih -Body $installerJson
            if ($v.executionStatus -eq 'IN_PROGRESS') { $v = Wait-Validation -Uri "https://$InstallerFqdn/v1/sddcs/validations/$($v.id)" -Headers $ih -Area 'VCF Installer' }
            Write-ValidationChecks $v 'VCF Installer'
        }
        catch { Add-Result 'VCF Installer' 'Validation' 'FAIL' (Get-ApiError $_) }
    }
}
if ($ValidateStretchSpec -and $stretchOut) {
    Write-Step 'Validating the stretch spec on SDDC Manager'
    if (-not $smHeaders) { Add-Result 'SDDC Manager' 'Stretch validation' 'SKIP' 'not connected to SDDC Manager' }
    elseif ((ConvertTo-SpecJson $stretchOut.Body) -match '"MISSING:') { Add-Result 'SDDC Manager' 'Stretch validation' 'SKIP' 'the stretch spec still has MISSING values; fill them in first' }
    else {
        try {
            $v = Invoke-Api -Uri "https://$SddcManagerFqdn/v1/clusters/$($stretchOut.ClusterId)/validations" -Method POST -Headers $smHeaders -Body (ConvertTo-SpecJson $stretchOut.Body)
            if ($v.executionStatus -eq 'IN_PROGRESS') { $v = Wait-Validation -Uri "https://$SddcManagerFqdn/v1/clusters/$($stretchOut.ClusterId)/validations/$($v.id)" -Headers $smHeaders -Area 'SDDC Manager' }
            Write-ValidationChecks $v 'SDDC Manager'
        }
        catch { Add-Result 'SDDC Manager' 'Stretch validation' 'FAIL' (Get-ApiError $_) }
    }
}

# Cell names that are not in this workbook
if ($Script:ByLabel.Count) {
    Add-Result 'Workbook' 'Cell names' 'WARN' ("{0} cell name(s) are not in this workbook, which can be another version than 9.1.1 / 9.1.2. These values were found by their label; check them: {1}" -f $Script:ByLabel.Count, ((@($Script:ByLabel.Keys | Select-Object -First 10 | ForEach-Object { "$_ -> $($Script:ByLabel[$_])" }) -join ', ') + $(if ($Script:ByLabel.Count -gt 10) { ', ...' })))
}

if ($Script:NoCell.Count) {
    Add-Result 'Workbook' 'Cells not found' 'WARN' ("{0} cell(s) were found neither by name nor by label. A required value is MISSING; an optional value is left out or keeps its default: {1}" -f $Script:NoCell.Count, (@($Script:NoCell.Keys | ForEach-Object { if ($Script:NoCell[$_] -eq $_) { $_ } else { "$_ ($($Script:NoCell[$_]))" } }) -join ', '))
}

# Missing values
Write-Step 'Values not found'
if ($Script:Missing.Count) { foreach ($m in $Script:Missing) { Add-Result 'Not found' $m.What 'MISSING' $m.Where } } else { Add-Result 'Not found' 'All required values' 'PASS' 'found' }

# What changed in the environment
$changes = @()
if ($commissionOut -and $commissionOut.PoolCreated) { $changes += "network pool '$($commissionOut.PoolName)' created" }
if ($commissionOut -and $commissionOut.Committed) { $changes += "hosts commissioned (task $($commissionOut.TaskId))" }

# Report
$reportFile = Join-Path $OutputFolder "$prefix-report.md"
$counts = $Script:Results | Group-Object Status | ForEach-Object { "$($_.Name): $($_.Count)" }
$md = New-Object System.Text.StringBuilder
[void]$md.AppendLine("# VCF spec builder report").AppendLine()
[void]$md.AppendLine("- Generated: $(Get-Date -Format 'yyyy-MM-dd HH:mm')  (script $ScriptVersion)")
[void]$md.AppendLine("- Workbook: $WorkbookPath")
[void]$md.AppendLine("- Task: $taskName")
if ($installer) { [void]$md.AppendLine("- Installer spec: $(Split-Path $installerFile -Leaf) (deployment option $DeploymentOption, workflowType $workflow)") }
if ($commissionFile) { [void]$md.AppendLine("- Commissioning spec: $(Split-Path $commissionFile -Leaf) - POST /v1/hosts/validations, then POST /v1/hosts") }
if ($poolFile) { [void]$md.AppendLine("- Network pool spec: $(Split-Path $poolFile -Leaf) - POST /v1/network-pools") }
if ($stretchFile) { [void]$md.AppendLine("- Stretch spec: $(Split-Path $stretchFile -Leaf) - POST /v1/clusters/$($stretchOut.ClusterId)/validations, then PATCH /v1/clusters/$($stretchOut.ClusterId)") }
[void]$md.AppendLine("- Changes made: $(if ($changes) { $changes -join '; ' } else { 'none' })")
[void]$md.AppendLine("- Values from 'Your Value': $Script:ValueCount; from samples: $Script:SampleCount; not found: $($Script:Missing.Count)")
[void]$md.AppendLine("- Results: $($counts -join ', ')").AppendLine()
if ($Script:Missing.Count) {
    [void]$md.AppendLine('## Not found').AppendLine().AppendLine('| What | Where |').AppendLine('|---|---|')
    foreach ($m in $Script:Missing) { [void]$md.AppendLine("| $($m.What -replace '\|', '/') | $($m.Where -replace '\|', '/') |") }
    [void]$md.AppendLine()
}
[void]$md.AppendLine('## All results').AppendLine().AppendLine('| Status | Area | Check | Detail |').AppendLine('|---|---|---|---|')
foreach ($r in $Script:Results) { [void]$md.AppendLine("| $($r.Status) | $($r.Area) | $($r.Check -replace '\|', '/') | $($r.Detail -replace '\|', '/') |") }
[IO.File]::WriteAllText($reportFile, $md.ToString(), $utf8)

Write-Step 'Done'
foreach ($f in $written) { Write-Host "  $f" }
Write-Host "  $reportFile"
$fails = @($Script:Results | Where-Object { $_.Status -eq 'FAIL' }).Count
$color = if ($fails -or $Script:Missing.Count) { 'Yellow' } else { 'Green' }
Write-Host ("  {0} failed check(s), {1} value(s) not found." -f $fails, $Script:Missing.Count) -ForegroundColor $color
if ($changes) { Write-Host ("  Changed in SDDC Manager: {0}." -f ($changes -join '; ')) -ForegroundColor Cyan }
else { Write-Host '  Nothing was changed in the environment.' }
$olderRuns = @(Get-ChildItem -LiteralPath $baseFolder -Directory | Where-Object { $_.Name -match '-\d{8}-\d{6}(-\d+)?$' -and $_.Name -ne (Split-Path $OutputFolder -Leaf) }).Count
if ($olderRuns) { Write-Host "  Reminder: $olderRuns older run folder(s) in $baseFolder can still contain plain-text passwords. Delete the ones you no longer need." -ForegroundColor Yellow }
[pscustomobject]@{ Task = $taskName; InstallerSpec = $installerFile; CommissionSpec = $commissionFile; NetworkPoolSpec = $poolFile; StretchSpec = $stretchFile; Report = $reportFile
    PoolCreated = [bool]($commissionOut -and $commissionOut.PoolCreated); HostsCommissioned = [bool]($commissionOut -and $commissionOut.Committed); Failed = $fails; Missing = $Script:Missing.Count 
}
#endregion
