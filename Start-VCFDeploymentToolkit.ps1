<#
.SYNOPSIS
    Start menu for the VCF Deployment Toolkit.

.DESCRIPTION
    Asks what you want to do, asks for the input that task needs and starts the script for it:

      Generate JSON files         New-VcfDeploymentSpec.ps1 -Menu
      Generate firewall rules     New-VcfFirewallOverview.ps1
      Test vSAN firewall ports    Test-VcfFirewallPorts.ps1, which asks its own questions
      Test connectivity and DNS   Test-VcfHostConnectivity.ps1, which asks its own questions
      Update port list            Update-VcfFirewallRules.ps1

    It starts with a short explanation of the toolkit. After a task you return to the menu. A task is only shown when its script is in this folder. The menu only fills in parameters: it shows the equivalent command line,
    and every script also works without it. Press Tab to complete a path. Works in Windows PowerShell 5.1 and PowerShell 7.

.EXAMPLE
    .\Start-VCFDeploymentToolkit.ps1

.NOTES
    Version 2.0

    Change history:
      2.0  New name: was Start-VcfDeploymentTool.ps1. New names and order of the tasks, and an explanation at the start.
      1.6  Firewall overview: rules for micro-segmentation with NSX.
      1.5  Firewall overview: with or without witness traffic separation.
      1.4  Ping and DNS test.
      1.3  The firewall port test asks its own questions.
      1.2  Firewall port test.
      1.1  Tab completes paths.
      1.0  First version.
#>
[CmdletBinding()]
param()

. (Join-Path (Join-Path $PSScriptRoot 'lib') 'Read-Path.ps1')
. (Join-Path (Join-Path $PSScriptRoot 'lib') 'Read-Answer.ps1')

# The menu, in this order. A task whose script is not in this folder is left out. To add a task, add an entry:
#   Script   the script to start, in the same folder as this one
#   Input    asks the questions and returns the parameters for the script
#   Guided   the script asks its own questions and shows its own command line
$Tasks = @(@(
    @{
        Name = 'Generate JSON files'; Description = 'for the VCF Installer and SDDC Manager'
        Script = 'New-VcfDeploymentSpec.ps1'; Guided = $true
        Input = { [ordered]@{ Menu = $true } }
    }
    @{
        Name = 'Generate firewall rules'; Description = 'Excel overview, and rules for NSX'
        Script = 'New-VcfFirewallOverview.ps1'
        Input = {
            $parameters = [ordered]@{ WorkbookPath = Read-Workbook }
            $folder = Read-Path 'Output folder' '.\vcf-specs'
            if ($folder -ne '.\vcf-specs') { $parameters.OutputFolder = $folder }
            $products = @((Read-Answer 'Products that the workbook does not mention, if you deploy them: products_dsm, products_live_recovery, products_private_ai, products_vdefend (Enter = none)') -split '[,\s]+' | Where-Object { $_ })
            if ($products) { $parameters.IncludeProduct = $products }
            Write-Host '  Only for a stretched cluster. y: the hosts reach the vSAN witness from their management address (vmk0). n: from their vSAN address.' -ForegroundColor Gray
            if ((Read-Answer 'Witness traffic separation? Same choice as for the stretch JSON (y/n)' 'y') -match '^n') { $parameters.SharedWitnessTraffic = $true }
            Write-Host '  Micro-segmentation of the management VMs with NSX needs vDefend. monitor: allow and log other traffic. block: block it.' -ForegroundColor Gray
            do { $nsx = Read-Answer 'Rules for NSX: none, monitor or block' 'none' } until ($nsx -in 'none', 'monitor', 'block')
            if ($nsx -ne 'none') {
                $parameters.NsxPolicy = (Get-Culture).TextInfo.ToTitleCase($nsx.ToLowerInvariant())
                do { $vcenter = Read-Answer 'vCenter: exclude (stays in the exclusion list of NSX), monitor or block' 'exclude' } until ($vcenter -in 'exclude', 'monitor', 'block')
                if ($vcenter -ne 'exclude') { $parameters.NsxVCenter = (Get-Culture).TextInfo.ToTitleCase($vcenter.ToLowerInvariant()) }
            }
            $parameters
        }
    }
    @{
        Name = 'Test vSAN firewall ports'; Description = 'between the ESX hosts and the vSAN witness'
        Script = 'Test-VcfFirewallPorts.ps1'; Guided = $true
        Input = { [ordered]@{} }
    }
    @{
        Name = 'Test connectivity and DNS'; Description = 'ping and name lookup from every ESX host'
        Script = 'Test-VcfHostConnectivity.ps1'; Guided = $true
        Input = { [ordered]@{} }
    }
    @{
        Name = 'Update port list'; Description = 'get the current firewall ports from Broadcom'
        Script = 'Update-VcfFirewallRules.ps1'
        Input = {
            Write-Host '  1) Update             - shows the changes and asks before it writes'
            Write-Host '  2) Only show changes'
            Write-Host '  3) Update from a file - for a computer without internet access'
            Write-Host '  4) Save to a file     - download the list for option 3'
            do { $choice = Read-Answer 'Choice' '1' } until ($choice -match '^[1-4]$')
            switch ($choice) {
                '1' { [ordered]@{} }
                '2' { [ordered]@{ WhatIf = $true } }
                '3' { [ordered]@{ InputPath = Read-ExistingFile 'Saved list' '' '.json' } }
                '4' { [ordered]@{ SavePath = Read-Path 'Save as' '.\broadcom-ports.json' '.json' } }
            }
        }
    }
) | Where-Object { Test-Path -LiteralPath (Join-Path $PSScriptRoot $_.Script) })

# A short version of README.md, shown once. Keep the lines under 80 characters, so they fit in a standard console.
Write-Host ''
Write-Host 'VCF Deployment Toolkit' -ForegroundColor Cyan
Write-Host @'
Prepares and checks a VMware Cloud Foundation 9.1 deployment, based on your
filled-in Planning and Preparation Workbook.

  Before    Generate the JSON files for the VCF Installer and SDDC Manager, and
            an Excel overview of the firewall rules to request.
  During    Test from the ESX hosts whether the vSAN ports are open, and
            whether ping and DNS work.

You need
  - The workbook for VCF 9.1.1 / 9.1.2 (.xlsx), saved in Excel.
  - For the two tests: SSH enabled on the ESX hosts, and the module Posh-SSH
    (Install-Module Posh-SSH -Scope CurrentUser).

Good to know
  - Results go to the folder vcf-specs, unless you choose another one.
  - The JSON files can contain plain-text passwords. Delete what you no longer
    need.
  - The toolkit never starts a deployment and never stretches a cluster. It
    asks before it changes anything in SDDC Manager.
  - Full documentation: README.md
'@

while ($true) {
    Write-Host ''
    Write-Host 'What do you want to do?' -ForegroundColor Cyan
    for ($i = 0; $i -lt $Tasks.Count; $i++) { Write-Host ('  {0}) {1,-25} - {2}' -f ($i + 1), $Tasks[$i].Name, $Tasks[$i].Description) }
    Write-Host '  Q) Quit'
    $choice = Read-Answer 'Choice' 'Q'
    if ($choice -eq 'Q') { return }
    $number = 0
    if (-not [int]::TryParse($choice, [ref]$number) -or $number -lt 1 -or $number -gt $Tasks.Count) {
        Write-Host "  Choose 1-$($Tasks.Count) or Q." -ForegroundColor Red
        continue
    }

    $task = $Tasks[$number - 1]
    Write-Host ''
    try {
        $parameters = & $task.Input
        if (-not $task.Guided) {
            Write-Host ''
            Write-Host 'Command line for next time:' -ForegroundColor Cyan
            Write-Host "  $(Format-CommandLine $task.Script $parameters)"
            Write-Host ''
        }
        # The scripts return an object for use in other scripts; here their messages on screen are enough.
        & (Join-Path $PSScriptRoot $task.Script) @parameters | Out-Null
    }
    catch { Write-Host "  $($task.Name) stopped: $($_.Exception.Message)" -ForegroundColor Red }
}
