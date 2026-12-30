# Connects to ESX hosts with SSH and runs commands there. Used by Test-VcfFirewallPorts.ps1 and Test-VcfHostConnectivity.ps1.
# Uses the variables $Force, $AcceptHostKey and $Script:Log of those scripts.

function ConvertTo-IPNumber([string]$Text) {
    if ($Text -notmatch '^\s*(\d{1,3})\.(\d{1,3})\.(\d{1,3})\.(\d{1,3})\s*$') { return $null }
    $number = [int64]0
    foreach ($i in 1..4) { if ([int]$Matches[$i] -gt 255) { return $null }; $number = $number * 256 + [int]$Matches[$i] }
    return $number
}
function ConvertTo-IPText([int64]$Number) { return (@(24, 16, 8, 0 | ForEach-Object { [math]::Floor($Number / [math]::Pow(2, $_)) % 256 }) -join '.') }
function Expand-Address([string]$Text) {
    # Every host address in the address of an endpoint. Subnets and missing values are left out.
    foreach ($line in ($Text -split "`n")) {
        if ($line -match '^([\d.]+)-([\d.]+)$') { $end = $Matches[2]; for ($i = ConvertTo-IPNumber $Matches[1]; $i -le (ConvertTo-IPNumber $end); $i++) { ConvertTo-IPText $i } }
        elseif ($line -and $line -notmatch '/|MISSING:|TO FILL IN:') { $line.Trim() }
    }
}

function Connect-EsxHost([string]$Address, $Cred, [string]$Role) {
    # One attempt with the given account and, when the host refuses it, one with another password. ESX locks an account after several failures.
    $options = @{ ComputerName = $Address; ConnectionTimeout = 15; ErrorAction = 'Stop'; WarningAction = 'SilentlyContinue' }
    if ($AcceptHostKey) { $options.AcceptKey = $true }
    try { return New-SSHSession -Credential $Cred @options }
    catch {
        if ($Force -or $_.Exception.Message -notmatch 'permission denied|authenticat|password') { throw }
        Write-Host "  $Address refuses this account." -ForegroundColor Yellow
        $other = Get-Credential -UserName $Cred.UserName -Message "Account for $Role $Address"
        if (-not $other) { throw }
        return New-SSHSession -Credential $other @options
    }
}
function Start-Remote($EsxNode, [string]$Command, [int]$Seconds) {
    # Starts a command and returns at once, so commands can run on all hosts at the same time.
    $ssh = $EsxNode.Connection.Session.CreateCommand($Command)
    $ssh.CommandTimeout = [TimeSpan]::FromSeconds($Seconds)
    return [pscustomobject]@{ Ssh = $ssh; Node = $EsxNode.Name; Command = $Command; Started = Get-Date; Wait = $ssh.BeginExecute() }
}
function Receive-Remote($Job) {
    # The output, or an empty text when the command failed or took too long. Everything goes to the log.
    $text = ''; $problem = ''
    try { $text = "$($Job.Ssh.EndExecute($Job.Wait))" } catch { $problem = "FAILED: $($_.Exception.Message)" }
    if ("$($Job.Ssh.Error)") { $problem += " STDERR: $($Job.Ssh.Error)" }
    $Script:Log.Add(('=== {0:HH:mm:ss} {1}, {2:N1} s: {3}' -f $Job.Started, $Job.Node, ((Get-Date) - $Job.Started).TotalSeconds, $Job.Command))
    if ($problem) { $Script:Log.Add($problem) }
    $Script:Log.Add($text)
    $Job.Ssh.Dispose()
    return $text
}
function Read-Remote($EsxNode, [string]$Command, [switch]$MayBeEmpty) {
    # Runs a command that only reads. ESX sometimes gives an error, for example when the list of connections changes while
    # it reads it, so this tries three times.
    foreach ($attempt in 1..3) {
        if ($attempt -gt 1) { Start-Sleep -Seconds 1 }
        $text = Receive-Remote (Start-Remote $EsxNode $Command 60)
        if ($text.Trim()) { $usable = $text -notmatch '(?m)^\s*(Unable to |Error|Unknown command)' } else { $usable = [bool]$MayBeEmpty }
        if ($usable) { break }
    }
    return [pscustomobject]@{ Text = $text; Usable = $usable }
}
