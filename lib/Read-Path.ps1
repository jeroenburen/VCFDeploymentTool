# Asks for a path with completion on Tab. Used by the menus of Start-VCFDeploymentToolkit.ps1 and New-VcfDeploymentSpec.ps1.
# Read-Host has no completion, and the completion of the PowerShell prompt also offers commands and adds quotes.

function Get-PathCompletion([string]$Text, [string]$Extension) {
    # The folders, and the files with this extension, that start with the text. Without extension: folders only.
    $Text = $Text.TrimStart('"', "'")
    $split = $Text.LastIndexOfAny([char[]]('\', '/')) + 1
    $parent = $Text.Substring(0, $split)
    $start = $Text.Substring($split)
    $folder = if ($parent) { $parent } else { '.' }
    foreach ($item in (Get-ChildItem -LiteralPath $folder -ErrorAction SilentlyContinue | Sort-Object Name)) {
        if (-not $item.Name.StartsWith($start, [StringComparison]::OrdinalIgnoreCase)) { continue }
        if ($item.PSIsContainer -or ($Extension -and $item.Extension -eq $Extension)) { $parent + $item.Name }
    }
}

function Edit-PathInput($State, [ConsoleKeyInfo]$Key, [string]$Extension) {
    # Applies one key to the text, the cursor and the list of completions.
    if ($Key.Key -eq 'Tab') {
        if ($null -eq $State.Completions) { $State.Completions = @(Get-PathCompletion $State.Text $Extension); $State.Index = -1 }
        $count = $State.Completions.Count
        if (-not $count) { $State.Completions = $null; return }
        if ($Key.Modifiers -band [ConsoleModifiers]::Shift) { $State.Index = if ($State.Index -le 0) { $count - 1 } else { $State.Index - 1 } }
        else { $State.Index = ($State.Index + 1) % $count }
        $State.Text = $State.Completions[$State.Index]
        $State.Cursor = $State.Text.Length
        return
    }
    # Any other key accepts the completion; the next Tab starts from the new text.
    $State.Completions = $null
    switch ($Key.Key) {
        'Backspace' { if ($State.Cursor -gt 0) { $State.Cursor--; $State.Text = $State.Text.Remove($State.Cursor, 1) }; return }
        'Delete' { if ($State.Cursor -lt $State.Text.Length) { $State.Text = $State.Text.Remove($State.Cursor, 1) }; return }
        'LeftArrow' { if ($State.Cursor -gt 0) { $State.Cursor-- }; return }
        'RightArrow' { if ($State.Cursor -lt $State.Text.Length) { $State.Cursor++ }; return }
        'Home' { $State.Cursor = 0; return }
        'End' { $State.Cursor = $State.Text.Length; return }
        'Escape' { $State.Text = ''; $State.Cursor = 0; return }
    }
    if (-not [char]::IsControl($Key.KeyChar)) { $State.Text = $State.Text.Insert($State.Cursor, [string]$Key.KeyChar); $State.Cursor++ }
}

function Test-KeyInput {
    # Without a real console, such as in PowerShell ISE or with redirected input, single keys cannot be read.
    try { [void][Console]::KeyAvailable; return -not [Console]::IsOutputRedirected -and [Console]::WindowWidth -gt 0 } catch { return $false }
}

function Read-Path([string]$Question, [string]$Default, [string]$Extension) {
    # Returns the path without quotes around it, or the default. -Extension limits the files that Tab offers.
    $prompt = if ($Default) { "$Question [$Default]: " } else { "${Question}: " }
    if (Test-KeyInput) {
        # The text stays on one line and scrolls sideways when it is too long.
        if ([Console]::WindowWidth - $prompt.Length -lt 40) { Write-Host $prompt; $prompt = '> ' }
        $state = @{ Text = ''; Cursor = 0; Completions = $null; Index = -1 }
        $first = 0
        while ($true) {
            $width = [math]::Max(1, [Console]::WindowWidth - $prompt.Length - 1)
            if ($state.Cursor -lt $first) { $first = $state.Cursor }
            if ($state.Cursor -gt $first + $width) { $first = $state.Cursor - $width }
            $first = [math]::Max(0, [math]::Min($first, $state.Text.Length - $width))
            $visible = $state.Text.Substring($first, [math]::Min($width, $state.Text.Length - $first))
            [Console]::Write("`r" + $prompt + $visible.PadRight($width) + "`r" + $prompt + $visible.Substring(0, $state.Cursor - $first))
            # Waiting in small steps keeps Ctrl+C working. Pasted text is handled as a whole before it is shown.
            while (-not [Console]::KeyAvailable) { Start-Sleep -Milliseconds 15 }
            $done = $false
            while (-not $done -and [Console]::KeyAvailable) {
                $key = [Console]::ReadKey($true)
                if ($key.Key -eq 'Enter') { $done = $true } else { Edit-PathInput $state $key $Extension }
            }
            if ($done) { break }
        }
        [Console]::WriteLine("`r" + $prompt + $state.Text)
        $answer = $state.Text
    }
    else { $answer = Read-Host ($prompt -replace ': $') }
    $answer = "$answer".Trim().Trim('"', "'")
    if ($answer) { return $answer }
    return $Default
}
