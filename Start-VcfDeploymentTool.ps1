<#
.SYNOPSIS
    Start menu for the VCF Deployment Tool.

.DESCRIPTION
    Asks what you want to do, asks for the input that task needs and starts the script for it:

      VCF JSON files      New-VcfDeploymentSpec.ps1 -Menu
      Firewall overview   New-VcfFirewallOverview.ps1
      Firewall rules      Update-VcfFirewallRules.ps1
      Firewall port test  Test-VcfFirewallPorts.ps1

    After a task you return to the menu. A task is only shown when its script is in this folder. The menu only fills in parameters: it shows the equivalent command line,
    and every script also works without it. Press Tab to complete a path. Works in Windows PowerShell 5.1 and PowerShell 7.

.EXAMPLE
    .\Start-VcfDeploymentTool.ps1

.NOTES
    Version 1.2

    Change history:
      1.2  Firewall port test.
      1.1  Tab completes paths.
      1.0  First version.
#>
[CmdletBinding()]
param()

. (Join-Path (Join-Path $PSScriptRoot 'lib') 'Read-Path.ps1')

function Read-Answer([string]$Question, [string]$Default) {
    $answer = Read-Host $(if ($Default) { "$Question [$Default]" } else { $Question })
    if ([string]::IsNullOrWhiteSpace($answer)) { return $Default }
    return $answer.Trim()
}

function Read-ExistingFile([string]$Question, [string]$Default, [string]$Extension) {
    # Asks until the file exists.
    while ($true) {
        $path = Read-Path $Question $Default $Extension
        if ($path -and (Test-Path -LiteralPath $path -PathType Leaf)) { return $path }
        Write-Host "  Not found: $path" -ForegroundColor Red
    }
}

function Read-Workbook {
    # Suggests the newest workbook in the current folder.
    $newest = Get-ChildItem -Path . -Filter '*.xlsx' -File -ErrorAction SilentlyContinue | Sort-Object LastWriteTime -Descending | Select-Object -First 1
    return Read-ExistingFile 'Workbook (.xlsx)' $newest.Name '.xlsx'
}

function Format-CommandLine([string]$Script, $Parameters) {
    $line = ".\$Script"
    foreach ($name in $Parameters.Keys) {
        $line += " -$name"
        if ($Parameters[$name] -isnot [bool]) { $line += ' ' + (@($Parameters[$name] | ForEach-Object { "'" + ($_ -replace "'", "''") + "'" }) -join ', ') }
    }
    return $line
}

# The menu, in this order. A task whose script is not in this folder is left out. To add a task, add an entry:
#   Script   the script to start, in the same folder as this one
#   Input    asks the questions and returns the parameters for the script
#   Guided   the script asks its own questions and shows its own command line
$Tasks = @(@(
    @{
        Name = 'VCF JSON files'; Description = 'for the VCF Installer and SDDC Manager'
        Script = 'New-VcfDeploymentSpec.ps1'; Guided = $true
        Input = { [ordered]@{ Menu = $true } }
    }
    @{
        Name = 'Firewall overview'; Description = 'Excel file with the firewall rules you need'
        Script = 'New-VcfFirewallOverview.ps1'
        Input = {
            $parameters = [ordered]@{ WorkbookPath = Read-Workbook }
            $folder = Read-Path 'Output folder' '.\vcf-specs'
            if ($folder -ne '.\vcf-specs') { $parameters.OutputFolder = $folder }
            $products = @((Read-Answer 'Products that the workbook does not mention, if you deploy them: products_dsm, products_live_recovery, products_private_ai, products_vdefend (Enter = none)') -split '[,\s]+' | Where-Object { $_ })
            if ($products) { $parameters.IncludeProduct = $products }
            $parameters
        }
    }
    @{
        Name = 'Firewall rules'; Description = 'update the port list from Broadcom'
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
    @{
        Name = 'Firewall port test'; Description = 'test the vSAN and witness rules between the ESX hosts'
        Script = 'Test-VcfFirewallPorts.ps1'
        Input = {
            $parameters = [ordered]@{}
            $list = { param($text) @($text -split '[,\s]+' | Where-Object { $_ }) }
            if ((Read-Answer 'Do you have a planning workbook for this environment? (y/n)' 'y') -notmatch '^n') {
                $parameters.WorkbookPath = Read-Workbook
                do { $domain = Read-Answer 'Domain: Mgmt or Wld' 'Mgmt' } until ($domain -in 'Mgmt', 'Wld')
                if ($domain -ne 'Mgmt') { $parameters.Domain = $domain }
                $hosts = @(& $list (Read-Answer 'Management addresses of the ESX hosts (Enter = from the workbook)'))
                if ($hosts) { $parameters.EsxHost = $hosts }
            }
            else {
                do { $hosts = @(& $list (Read-Answer 'Management addresses of the ESX hosts, with commas in between')) } until ($hosts)
                $parameters.EsxHost = $hosts
                $witness = Read-Answer 'Management address of the vSAN witness (Enter = none)'
                if ($witness) { $parameters.WitnessHost = $witness }
            }
            if ((Read-Answer 'Also test between hosts in the same subnet? (y/n)' 'n') -match '^y') { $parameters.IncludeSameSubnet = $true }
            if ((Read-Answer 'Only show the plan, without sending anything? (y/n)' 'y') -notmatch '^n') { $parameters.PlanOnly = $true }
            $parameters
        }
    }
) | Where-Object { Test-Path -LiteralPath (Join-Path $PSScriptRoot $_.Script) })

while ($true) {
    Write-Host ''
    Write-Host 'VCF Deployment Tool' -ForegroundColor Cyan
    Write-Host 'What do you want to do?'
    for ($i = 0; $i -lt $Tasks.Count; $i++) { Write-Host ('  {0}) {1,-18} - {2}' -f ($i + 1), $Tasks[$i].Name, $Tasks[$i].Description) }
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
