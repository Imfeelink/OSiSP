param(
    [string]$Docx = "report\Lab_4_Kryshalovich.docx"
)

$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
$docxPath = Join-Path $root $Docx

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
    $doc = $word.Documents.Open($docxPath)
    if ($doc.TablesOfContents.Count -gt 0) {
        $doc.TablesOfContents(1).Update()
    }
    [void]$doc.Fields.Update()
    $doc.Save()
    $doc.Close($false)
    Write-Host "TOC updated: $docxPath"
}
finally {
    $word.Quit()
}
