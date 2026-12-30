# Asks questions with a default answer. Used by Start-VcfDeploymentTool.ps1 and Test-VcfFirewallPorts.ps1. Needs Read-Path.ps1.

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
        if ($Parameters[$name] -isnot [bool] -and $Parameters[$name] -isnot [switch]) { $line += ' ' + (@($Parameters[$name] | ForEach-Object { "'" + ($_ -replace "'", "''") + "'" }) -join ', ') }
    }
    return $line
}
