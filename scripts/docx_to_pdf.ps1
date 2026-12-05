param(
    [string]$Docx,
    [string]$Pdf
)
$ErrorActionPreference = 'Stop'
$log = Join-Path $env:TEMP 'docx_to_pdf.log'
"start $(Get-Date -Format o)" | Set-Content -Path $log
$word = New-Object -ComObject Word.Application
"com created" | Add-Content -Path $log
$word.Visible = $false
$word.DisplayAlerts = 0
$word.AutomationSecurity = 3
"opening $Docx" | Add-Content -Path $log
$doc = $word.Documents.Open($Docx, [ref]$false, [ref]$false, [ref]$false)
"opened" | Add-Content -Path $log
try {
    $doc.Fields.Update() | Out-Null
    "fields updated" | Add-Content -Path $log
} catch {
    "fields update failed: $($_.Exception.Message)" | Add-Content -Path $log
}
try {
    foreach ($toc in $doc.TablesOfContents) { $toc.Update() }
    "toc updated" | Add-Content -Path $log
} catch {
    "toc update failed: $($_.Exception.Message)" | Add-Content -Path $log
}
$doc.Save()
"saved" | Add-Content -Path $log
$doc.ExportAsFixedFormat($Pdf, 17)
"pdf exported" | Add-Content -Path $log
$pages = $doc.ComputeStatistics(2)
"pages=$pages" | Add-Content -Path $log
$doc.Close(0)
$word.Quit()
"done" | Add-Content -Path $log
