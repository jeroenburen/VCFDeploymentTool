#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Runs the menu with prepared answers. Most tests use stand-ins for the scripts that record their parameters.

BeforeAll {
    . (Join-Path $PSScriptRoot 'TestWorkbook.ps1')
    $Root = Split-Path $PSScriptRoot -Parent

    function Invoke-StartMenu {
        # Gives the answers one by one and returns the text on screen. Fails when the menu asks more than expected.
        param([string[]]$Answers)
        $AnswerQueue = New-Object System.Collections.Generic.Queue[string]
        foreach ($a in $Answers) { $AnswerQueue.Enqueue($a) }
        Mock Read-Host { if (-not $AnswerQueue.Count) { throw "Unexpected question: $Prompt" }; $AnswerQueue.Dequeue() }
        Push-Location $Work
        try { & (Join-Path $Fake 'Start-VCFDeploymentToolkit.ps1') 6>&1 | Out-String -Width 500 } finally { Pop-Location }
        $AnswerQueue.Count | Should -Be 0 -Because 'every answer should be used'
    }
    function Get-Call { if (Test-Path "$Fake/calls.json") { Get-Content "$Fake/calls.json" | ForEach-Object { $_ | ConvertFrom-Json } } }
}

Describe 'Start menu' {
    BeforeEach {
        $Fake = Join-Path $TestDrive ([guid]::NewGuid().ToString())
        $Work = Join-Path $Fake 'work'
        [void](New-Item -ItemType Directory -Path $Work)
        Copy-Item (Join-Path $Root 'Start-VCFDeploymentToolkit.ps1') $Fake
        [void](New-Item -ItemType Directory -Path (Join-Path $Fake 'lib'))
        # Read-Host instead of single keys, also when the tests run in a real console
        Set-Content (Join-Path (Join-Path $Fake 'lib') 'Read-Path.ps1') ((Get-Content (Join-Path (Join-Path $Root 'lib') 'Read-Path.ps1') -Raw) + "`nfunction Test-KeyInput { `$false }")
        $record = '$PSBoundParameters.Script = $MyInvocation.MyCommand.Name; Add-Content "$PSScriptRoot/calls.json" ($PSBoundParameters | ConvertTo-Json -Compress); "RESULT OBJECT"'
        Copy-Item (Join-Path (Join-Path $Root 'lib') 'Read-Answer.ps1') (Join-Path $Fake 'lib')
        Set-Content (Join-Path $Fake 'New-VcfDeploymentSpec.ps1') "param([switch]`$Menu, [string]`$Task)`n`$PSBoundParameters.Menu = [bool]`$Menu`n$record"
        Set-Content (Join-Path $Fake 'New-VcfFirewallOverview.ps1') "param([string]`$WorkbookPath, [string]`$OutputFolder, [string[]]`$IncludeProduct, [switch]`$SharedWitnessTraffic, [string]`$NsxPolicy, [string]`$NsxVCenter)`n`$PSBoundParameters.SharedWitnessTraffic = [bool]`$SharedWitnessTraffic`nif (`$IncludeProduct -contains 'wrong') { throw 'Unknown product' }`n$record"
        Set-Content (Join-Path $Fake 'Update-VcfFirewallRules.ps1') "param([string]`$InputPath, [string]`$SavePath, [switch]`$WhatIf)`n`$PSBoundParameters.WhatIf = [bool]`$WhatIf`n$record"
        Set-Content (Join-Path $Fake 'Test-VcfFirewallPorts.ps1') "param([string]`$WorkbookPath, [string]`$Domain, [string[]]`$EsxHost, [string]`$WitnessHost, [switch]`$IncludeSameSubnet, [switch]`$PlanOnly)`n`$PSBoundParameters.PlanOnly = [bool]`$PlanOnly; `$PSBoundParameters.IncludeSameSubnet = [bool]`$IncludeSameSubnet`n$record"
        Set-Content (Join-Path $Fake 'Test-VcfHostConnectivity.ps1') "param([string]`$WorkbookPath)`n$record"
        Set-Content (Join-Path $Work 'pnp.xlsx') 'x'
    }

    Context 'Choosing a task' {
        It 'shows the tasks in order' {
            $screen = Invoke-StartMenu 'q'
            $names = [regex]::Matches($screen, '(?m)^  (\d\) .+?) +- ') | ForEach-Object { $_.Groups[1].Value }
            $names | Should -Be @('1) Generate bringup JSON', '2) Generate firewall rules', '3) Test vSAN firewall ports', '4) Generate cluster stretch JSON', '5) Test connectivity and DNS', '6) Update port list')
        }
        It 'explains the toolkit once, in lines that fit in a standard console' {
            $screen = Invoke-StartMenu 'x', 'q'
            [regex]::Matches($screen, 'VCF Deployment Toolkit').Count | Should -Be 1
            [regex]::Matches($screen, 'What do you want to do').Count | Should -Be 2
            $screen -split '\r?\n' | Where-Object { $_.Length -ge 80 } | Should -BeNullOrEmpty
        }
        It 'quits without starting anything on "<Answer>"' -TestCases @(@{ Answer = 'q' }, @{ Answer = '' }) {
            param($Answer)
            Invoke-StartMenu $Answer | Should -Match 'What do you want to do'
            Get-Call | Should -BeNullOrEmpty
        }
        It 'asks again after a wrong choice' {
            Invoke-StartMenu '0', '99', 'x', 'q' | Should -Match 'Choose 1-\d+ or Q'
            Get-Call | Should -BeNullOrEmpty
        }
        It 'starts the task <Expected> for cluster stretch option "<Option>"' -TestCases @(
            @{ Option = ''; Expected = 'Commission' }
            @{ Option = '1'; Expected = 'Commission' }
            @{ Option = '2'; Expected = 'Stretch' }
        ) {
            param($Option, $Expected)
            [void](Invoke-StartMenu '4', 'x', $Option, 'q')
            (Get-Call).Script | Should -Be 'New-VcfDeploymentSpec.ps1'
            (Get-Call).Menu | Should -BeTrue
            (Get-Call).Task | Should -Be $Expected
        }
        It 'leaves the questions for the bringup JSON to the menu of that script' {
            $screen = Invoke-StartMenu '1', 'q'
            $call = Get-Call
            $call.Script | Should -Be 'New-VcfDeploymentSpec.ps1'
            $call.Menu | Should -BeTrue
            $call.Task | Should -Be 'Installer'
            $screen | Should -Not -Match 'Command line for next time|RESULT OBJECT'
        }
        It 'returns to the menu, so several tasks can follow each other' {
            [void](Invoke-StartMenu '1', '2', '', '', '', '', '', 'q')
            (Get-Call).Script | Should -Be @('New-VcfDeploymentSpec.ps1', 'New-VcfFirewallOverview.ps1')
        }
        It 'leaves the questions of the port test to that script' {
            $screen = Invoke-StartMenu '3', 'q'
            $screen | Should -Not -Match 'Command line for next time'
            $screen | Should -Match 'Run this test again after the stretch'
            $call = Get-Call
            $call.Script | Should -Be 'Test-VcfFirewallPorts.ps1'
            $call.PSObject.Properties.Name | Should -Not -Contain 'EsxHost'
        }
        It 'starts the test of connectivity and DNS' {
            Invoke-StartMenu '5', 'q' | Should -Not -Match 'Command line for next time'
            (Get-Call).Script | Should -Be 'Test-VcfHostConnectivity.ps1'
        }
        It 'leaves out a task whose script is not there' {
            Remove-Item (Join-Path $Fake 'Update-VcfFirewallRules.ps1'), (Join-Path $Fake 'Test-VcfFirewallPorts.ps1'), (Join-Path $Fake 'Test-VcfHostConnectivity.ps1')
            Invoke-StartMenu '4', 'q' | Should -Not -Match '4\)'
            Get-Call | Should -BeNullOrEmpty
            Remove-Item (Join-Path $Fake 'New-VcfFirewallOverview.ps1')
            Invoke-StartMenu '3', 'q' | Should -Match 'Choose 1-2 or Q'
        }
    }

    Context 'Input for the firewall overview' {
        It 'suggests the workbook in the current folder and passes only what differs from the defaults' {
            $screen = Invoke-StartMenu '2', '', '', '', '', '', 'q'
            $call = Get-Call
            $call.SharedWitnessTraffic | Should -BeFalse
            $call.WorkbookPath | Should -Be 'pnp.xlsx'
            $call.PSObject.Properties.Name | Should -Not -Contain 'OutputFolder'
            $call.PSObject.Properties.Name | Should -Not -Contain 'IncludeProduct'
            $screen | Should -Match ([regex]::Escape(".\New-VcfFirewallOverview.ps1 -WorkbookPath 'pnp.xlsx'"))
        }
        It 'asks again until the workbook exists and accepts a path in quotes' {
            Set-Content (Join-Path $Work "it's.xlsx") 'x'
            $screen = Invoke-StartMenu '2', 'missing.xlsx', "`"it's.xlsx`"", '', '', '', '', 'q'
            $screen | Should -Match 'Not found: missing.xlsx'
            $screen | Should -Match "-WorkbookPath 'it''s.xlsx'"
            (Get-Call).WorkbookPath | Should -Be "it's.xlsx"
        }
        It 'passes the output folder and extra products' {
            $screen = Invoke-StartMenu '2', 'pnp.xlsx', 'out', 'products_dsm, products_vdefend', '', '', 'q'
            $call = Get-Call
            $call.OutputFolder | Should -Be 'out'
            $call.IncludeProduct | Should -Be @('products_dsm', 'products_vdefend')
            $screen | Should -Match "-OutputFolder 'out' -IncludeProduct 'products_dsm', 'products_vdefend'"
        }
        It 'passes the choice for shared witness traffic' {
            Invoke-StartMenu '2', '', '', '', 'n', '', 'q' | Should -Match "-WorkbookPath 'pnp.xlsx' -SharedWitnessTraffic"
            (Get-Call).SharedWitnessTraffic | Should -BeTrue
        }
        It 'passes the choices for NSX and asks about vCenter only then' {
            Invoke-StartMenu '2', '', '', '', '', 'other', 'monitor', '', 'q' | Should -Match "-WorkbookPath 'pnp.xlsx' -NsxPolicy 'Monitor'\s"
            Invoke-StartMenu '2', '', '', '', '', 'block', 'monitor', 'q' | Should -Match "-NsxPolicy 'Block' -NsxVCenter 'Monitor'"
            (Get-Call)[-1].NsxVCenter | Should -Be 'Monitor'
        }
        It 'shows an error of the script and returns to the menu' {
            Invoke-StartMenu '2', '', '', 'wrong', '', '', 'q' | Should -Match 'Generate firewall rules stopped: Unknown product'
        }
    }

    Context 'Input for the update of the firewall rules' {
        It 'passes <Expected> for option "<Option>"' -TestCases @(
            @{ Option = ''; More = @(); Expected = '' }
            @{ Option = '2'; More = @(); Expected = ' -WhatIf' }
            @{ Option = '3'; More = @('missing.json', 'pnp.xlsx'); Expected = " -InputPath 'pnp.xlsx'" }
            @{ Option = '4'; More = @('list.json'); Expected = " -SavePath 'list.json'" }
        ) {
            param($Option, $More, $Expected)
            $screen = Invoke-StartMenu (@('6', $Option) + $More + 'q')
            $screen | Should -Match ([regex]::Escape(".\Update-VcfFirewallRules.ps1$Expected") + '\s*\r?\n')
            $call = Get-Call
            $call.WhatIf | Should -Be ($Option -eq '2')
            $call.InputPath | Should -Be $(if ($Option -eq '3') { 'pnp.xlsx' })
            $call.SavePath | Should -Be $(if ($Option -eq '4') { 'list.json' })
        }
    }

    Context 'With the real scripts' {
        It 'builds the installer JSON through the guided start' {
            Remove-Item (Join-Path $Work 'pnp.xlsx')
            Copy-Item (Join-Path $Root 'New-VcfDeploymentSpec.ps1') $Fake -Force
            New-TestWorkbook -Path (Join-Path $Work 'pnp.xlsx') -Changes @{}
            # Workbook, no connection, transport zone, output folder, overwrite, copies without passwords, run
            $screen = Invoke-StartMenu '1', '', 'n', '', '', '', '', 'y', 'q'
            $screen | Should -Not -Match 'stopped:'
            @(Get-ChildItem (Join-Path $Work 'vcf-specs') -Recurse -Filter '*.json').Count | Should -Be 1
        }
        It 'asks for the witness traffic of the stretch spec' {
            Remove-Item (Join-Path $Work 'pnp.xlsx')
            Copy-Item (Join-Path $Root 'New-VcfDeploymentSpec.ps1') $Fake -Force
            New-TestWorkbook -Path (Join-Path $Work 'pnp.xlsx') -Changes @{}
            # Stretch, workbook, no connection, no separation, output folder, overwrite, copies without passwords, run
            Invoke-StartMenu '4', '2', '', 'n', 'n', '', '', '', 'y', 'q' | Should -Match "-Task 'Stretch' -Offline -SharedWitnessTraffic"
            $json = Get-ChildItem (Join-Path $Work 'vcf-specs') -Recurse -Filter '*.json'
            Get-Content $json.FullName -Raw | Should -Match '"witnessTrafficSharedWithVsanTraffic": +true'
        }
        It 'uses parameters that the firewall overview has' {
            $real = (Get-Command (Join-Path $Root 'New-VcfFirewallOverview.ps1')).Parameters.Keys
            foreach ($p in 'WorkbookPath', 'OutputFolder', 'IncludeProduct', 'SharedWitnessTraffic', 'NsxPolicy', 'NsxVCenter') { $real | Should -Contain $p }
        }
    }
}
