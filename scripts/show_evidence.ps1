param([Parameter(ValueFromRemainingArguments = $true)][string[]]$Files)
Set-Location (Split-Path $PSScriptRoot -Parent)
chcp 65001 | Out-Null
[Console]::OutputEncoding = [System.Text.Encoding]::UTF8
$OutputEncoding = [System.Text.Encoding]::UTF8
$Host.UI.RawUI.WindowTitle = "DAE S15 - evidencia"
$Host.UI.RawUI.BackgroundColor = "Black"
$Host.UI.RawUI.ForegroundColor = "Gray"
Clear-Host
foreach ($f in $Files) {
    $relative = Resolve-Path -Relative $f
    Write-Host "PS> Get-Content $relative" -ForegroundColor Yellow
    Get-Content -Path $f -Raw -Encoding UTF8
    Write-Host ""
}
Write-Host "Ventana de evidencia. Se cierra automaticamente." -ForegroundColor DarkGray
while ($true) { Start-Sleep -Seconds 60 }
