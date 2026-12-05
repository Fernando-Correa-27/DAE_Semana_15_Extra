param(
    [Parameter(Mandatory = $true)][string]$OutFile,
    [Parameter(Mandatory = $true, ValueFromRemainingArguments = $true)][string[]]$Evidence
)
$cwd = Split-Path $PSScriptRoot -Parent
$wtArgs = @('-w', 'new', '-d', $cwd, 'powershell', '-NoProfile', '-ExecutionPolicy', 'Bypass', '-File', (Join-Path $cwd 'scripts\show_evidence.ps1'))
$wtArgs += $Evidence
Start-Process wt -ArgumentList $wtArgs | Out-Null
Start-Sleep -Seconds 4
$term = Get-Process WindowsTerminal | Sort-Object Id -Descending | Select-Object -First 1
if (-not $term) { throw 'Windows Terminal did not start' }
& (Join-Path $cwd 'scripts\capture_window.ps1') -ProcessId $term.Id -OutFile (Join-Path $cwd $OutFile) -X 10 -Y 10 -Width 1500 -Height 820
Stop-Process -Id $term.Id -Force
Start-Sleep -Milliseconds 500
