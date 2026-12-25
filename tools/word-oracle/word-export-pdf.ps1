param([Parameter(Mandatory=$true)][string]$Docx,[Parameter(Mandatory=$true)][string]$OutPdf)
$ErrorActionPreference = 'Stop'
$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
try {
  $doc = $word.Documents.Open($Docx, $false, $true)
  $doc.ExportAsFixedFormat($OutPdf, 17)
  $doc.Close($false)
  Write-Output ("exported: " + $OutPdf)
} finally {
  $word.Quit()
}