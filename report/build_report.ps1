$ErrorActionPreference = "Stop"
$root = Split-Path -Parent $PSScriptRoot
Set-Location $root

python report\generate_report.py
if ($LASTEXITCODE -ne 0) { throw "generate_report.py failed" }

powershell -NoProfile -ExecutionPolicy Bypass -File report\update_toc.ps1
if ($LASTEXITCODE -ne 0) { throw "update_toc.ps1 failed" }

python report\generate_pdf.py
if ($LASTEXITCODE -ne 0) { throw "generate_pdf.py failed" }

Write-Host "Report build complete: report\Lab_4_Kryshalovich.docx and .pdf"
