#Requires -Modules @{ ModuleName = 'Pester'; ModuleVersion = '5.0.0' }
# Tests completion and editing with prepared keys, without a console.

BeforeAll {
    . (Join-Path (Join-Path (Split-Path $PSScriptRoot -Parent) 'lib') 'Read-Path.ps1')

    function New-Key([string]$Name, [switch]$Shift) { New-Object ConsoleKeyInfo ([char]0), ([ConsoleKey]$Name), $Shift, $false, $false }
    function Send-Key {
        # Text is typed character by character; <Tab>, <Shift+Tab>, <Home> and so on are keys. Returns the text.
        param([string]$Keys, [string]$Extension = '.xlsx')
        $state = @{ Text = ''; Cursor = 0; Completions = $null; Index = -1 }
        foreach ($m in [regex]::Matches($Keys, '<(Shift\+)?(\w+)>|.')) {
            $key = if ($m.Groups[2].Success) { New-Key $m.Groups[2].Value -Shift:$m.Groups[1].Success } else { New-Object ConsoleKeyInfo $m.Value[0], ([ConsoleKey]::A), $false, $false, $false }
            Edit-PathInput $state $key $Extension
        }
        $state.Text
    }
    $folder = Join-Path $TestDrive 'work'
    foreach ($name in 'Customer A', 'Customer B', 'other') { [void](New-Item -ItemType Directory -Path (Join-Path $folder $name) -Force) }
    foreach ($name in 'pnp-1.xlsx', 'pnp-2.XLSX', 'pnp-3.docx', "Customer A/it's [1].xlsx") { Set-Content -LiteralPath (Join-Path $folder $name) 'x' }
    Push-Location $folder
}
AfterAll { Pop-Location }

Describe 'Completion with Tab' {
    It 'offers folders and files with the extension, one per Tab' {
        Send-Key '<Tab>' | Should -Be 'Customer A'
        Send-Key 'p<Tab>' | Should -Be 'pnp-1.xlsx'
        Send-Key 'p<Tab><Tab>' | Should -Be 'pnp-2.XLSX'
        Send-Key 'p<Tab><Tab><Tab>' | Should -Be 'pnp-1.xlsx'
    }
    It 'goes back with Shift+Tab' {
        Send-Key 'p<Tab><Tab><Shift+Tab>' | Should -Be 'pnp-1.xlsx'
        Send-Key 'p<Shift+Tab>' | Should -Be 'pnp-2.XLSX'
    }
    It 'ignores upper and lower case and continues inside a folder with <Separator>' -TestCases @(@{ Separator = '/' }, @{ Separator = '\' }) {
        param($Separator)
        Send-Key "CUST<Tab>$Separator<Tab>" | Should -Be "Customer A${Separator}it's [1].xlsx"
    }
    It 'completes a full path, also after a quote' {
        Send-Key "$folder/pnp<Tab>" | Should -Be "$folder/pnp-1.xlsx"
        Send-Key "`"$folder/pnp<Tab>" | Should -Be "$folder/pnp-1.xlsx"
    }
    It 'offers only folders without an extension' {
        Send-Key 'p<Tab>' -Extension '' | Should -Be 'p'
        Send-Key 'o<Tab>' -Extension '' | Should -Be 'other'
    }
    It 'keeps the text when nothing matches' {
        Send-Key 'nothing<Tab>' | Should -Be 'nothing'
        Send-Key 'no/such/folder<Tab>' | Should -Be 'no/such/folder'
    }
}

Describe 'Editing' {
    It 'gives "<Expected>" for <Keys>' -TestCases @(
        @{ Keys = 'abc<Backspace>'; Expected = 'ab' }
        @{ Keys = 'abc<LeftArrow><LeftArrow>X'; Expected = 'aXbc' }
        @{ Keys = 'abc<Home><Delete><RightArrow>X<End>Y'; Expected = 'bXcY' }
        @{ Keys = '<Backspace><Delete><LeftArrow><RightArrow><F5>a'; Expected = 'a' }
        @{ Keys = 'abc<Escape>d'; Expected = 'd' }
    ) {
        param($Keys, $Expected)
        Send-Key $Keys | Should -BeExactly $Expected
    }
}

Describe 'Read-Path without a console' {
    BeforeAll { Mock Test-KeyInput { $false } }
    It 'removes quotes and uses the default for an empty answer' {
        Mock Read-Host { '"C:\My files\pnp.xlsx"' }
        Read-Path 'Workbook' 'default.xlsx' '.xlsx' | Should -Be 'C:\My files\pnp.xlsx'
        Mock Read-Host { '' }
        Read-Path 'Workbook' 'default.xlsx' '.xlsx' | Should -Be 'default.xlsx'
    }
}
