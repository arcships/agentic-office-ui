#requires -Version 5.1
<#
.SYNOPSIS
  Record a Microsoft Word oracle for a DOCX: per-paragraph page/position
  anchors plus page geometry, as a frozen, hash-addressed reference.

.DESCRIPTION
  The oracle answers one narrow question: how did this exact DOCX render in
  this recorded Word environment? It records:
    - source DOCX SHA-256 and size
    - page count and per-section page size / margins in points
    - per-paragraph page index and collapsed start position in points, taken from
      the Word object model (no PDF text extraction needed)
    - the distinct fonts and sizes actually used
    - environment: Word version/build, locale, timezone, capture time

  Positions come from Range.Information:
    wdActiveEndPageNumber              = 3
    wdHorizontalPositionRelativeToPage = 5
    wdVerticalPositionRelativeToPage   = 6
  Values are points relative to the page area top-left; CSS px = pt * 4/3
  at 96 DPI and 100% zoom.

  PDF export (-WithPdf) is opt-in: on some Windows hosts the automation PDF
  export blocks indefinitely (see README.md). Geometry anchors do not depend
  on it.

.EXAMPLE
  powershell -NoProfile -ExecutionPolicy Bypass -File tools/word-oracle/record-word-oracle.ps1 -Docx apps/demo/public/samples/chinese-mixed.docx -OutDir tests/fidelity-corpus/oracles
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$Docx,
  [Parameter(Mandatory = $true)][string]$OutDir,
  [string]$CaseId,
  [switch]$WithPdf,
  [switch]$WithCharacterAnchors
)

$ErrorActionPreference = 'Stop'

function Get-Sha256([string]$path) {
  $sha = [System.Security.Cryptography.SHA256]::Create()
  try {
    $fs = [System.IO.File]::OpenRead($path)
    try { return ([BitConverter]::ToString($sha.ComputeHash($fs)) -replace '-', '').ToLowerInvariant() }
    finally { $fs.Dispose() }
  } finally { $sha.Dispose() }
}

$sourcePath = (Resolve-Path -LiteralPath $Docx).ProviderPath
if (-not $CaseId) { $CaseId = [System.IO.Path]::GetFileNameWithoutExtension($sourcePath) }

$caseDir = Join-Path $OutDir $CaseId
New-Item -ItemType Directory -Force -Path $caseDir | Out-Null

# Work on an unblocked temp copy: a file carrying Mark-of-the-Web opens in
# Protected View, where automation calls block behind a hidden dialog.
$tempDocx = Join-Path $env:TEMP ('word-oracle-' + [guid]::NewGuid().ToString('N') + '.docx')
Copy-Item -LiteralPath $sourcePath -Destination $tempDocx -Force
Unblock-File -LiteralPath $tempDocx

$word = New-Object -ComObject Word.Application
$word.Visible = $false
$word.DisplayAlerts = 0
$doc = $null
try {
  $doc = $word.Documents.Open($tempDocx, $false, $true)
  $doc.Repaginate()

  $pageCount = [int]$doc.ComputeStatistics(2)

  $pdfRecord = $null
  if ($WithPdf) {
    $pdfPath = Join-Path $caseDir 'reference.pdf'
    $doc.ExportAsFixedFormat($pdfPath, 17)
    $pdfRecord = [ordered]@{
      path      = 'reference.pdf'
      sha256    = (Get-Sha256 $pdfPath)
      bytes     = (Get-Item -LiteralPath $pdfPath).Length
      pageCount = $pageCount
    }
  }

  $sections = @()
  for ($i = 1; $i -le $doc.Sections.Count; $i++) {
    $ps = $doc.Sections.Item($i).PageSetup
    $sections += [ordered]@{
      index          = $i
      widthPt        = [math]::Round([double]$ps.PageWidth, 3)
      heightPt       = [math]::Round([double]$ps.PageHeight, 3)
      topMarginPt    = [math]::Round([double]$ps.TopMargin, 3)
      bottomMarginPt = [math]::Round([double]$ps.BottomMargin, 3)
      leftMarginPt   = [math]::Round([double]$ps.LeftMargin, 3)
      rightMarginPt  = [math]::Round([double]$ps.RightMargin, 3)
    }
  }

  $paragraphs = New-Object System.Collections.Generic.List[object]
  $fonts = @{}
  $total = $doc.Paragraphs.Count
  for ($i = 1; $i -le $total; $i++) {
    $range = $doc.Paragraphs.Item($i).Range
    $start = [int]$range.Start
    $probe = $doc.Range($start, $start)
    $entry = [ordered]@{ index = $i; text = ($range.Text -replace '[\r\n\a]+$', '') }
    try {
      $entry.page = [int]$probe.Information(3)
      $entry.xPt  = [math]::Round([double]$probe.Information(5), 3)
      $entry.yPt  = [math]::Round([double]$probe.Information(6), 3)
    } catch {
      $entry.page = $null; $entry.xPt = $null; $entry.yPt = $null
    }
    $fontName = [string]$probe.Font.Name
    $fontSize = [double]$probe.Font.Size
    $entry.fontName   = $fontName
    $entry.fontSizePt = $fontSize
    if ($fontName) {
      $key = '{0}|{1}' -f $fontName, $fontSize
      if (-not $fonts.ContainsKey($key)) { $fonts[$key] = 0 }
      $fonts[$key] = $fonts[$key] + 1
    }
    $paragraphs.Add($entry)
  }

  # Selection changes the view, so leave the legacy anchor pass untouched.
  if ($WithCharacterAnchors) {
    foreach ($entry in $paragraphs) {
      $match = [regex]::Match($entry.text, '[\uD800-\uDBFF][\uDC00-\uDFFF]|[^\s\p{C}]')
      if (!$match.Success) { continue }
      try {
        $start = [int]$doc.Paragraphs.Item($entry.index).Range.Start + $match.Index
        $character = $doc.Range($start, ($start + $match.Length))
        # Range.Text can be a display projection (e.g. a field result).
        if ($character.Text -cne $match.Value) { continue }
        $character.Select()
        $selection = $word.Selection
        $selection.Collapse(1) # wdCollapseStart
        $page = [int]$selection.Information(3)
        $x = [double]$selection.Information(5)
        $y = [double]$selection.Information(6)
        if ($page -gt 0 -and $x -ge 0 -and $y -ge 0) {
          $entry.firstCharacterSelection = [ordered]@{
            page = $page
            xPt  = [math]::Round($x, 3)
            yPt  = [math]::Round($y, 3)
          }
        }
      } catch {
        # Missing diagnostic coordinates must not replace the legacy anchor.
      }
    }
  }

  $fontUsage = @($fonts.GetEnumerator() | Sort-Object -Property Value -Descending | ForEach-Object {
    $pair = $_.Key -split '\|'
    [ordered]@{ family = $pair[0]; sizePt = [double]$pair[1]; paragraphs = $_.Value }
  })

  $manifest = [ordered]@{
    schemaVersion  = 1
    caseId         = $CaseId
    provider       = [ordered]@{
      id          = 'microsoft-word-desktop'
      displayName = 'Microsoft Word Desktop'
      version     = [string]$word.Version
      build       = [string]$word.Build
    }
    environment    = [ordered]@{
      platform   = 'win32'
      locale     = (Get-Culture).Name
      timezone   = [System.TimeZoneInfo]::Local.Id
      capturedAt = (Get-Date).ToUniversalTime().ToString('yyyy-MM-ddTHH:mm:ssZ')
      fontPolicy = 'host'
    }
    source         = [ordered]@{
      path         = [System.IO.Path]::GetFileName($sourcePath)
      # Repo-relative path as passed in, so the corpus manifest keeps a stable
      # pointer even when two sources share a file name.
      recordedPath = ($Docx -replace '\\', '/')
      sha256       = (Get-Sha256 $sourcePath)
      bytes        = (Get-Item -LiteralPath $sourcePath).Length
    }
    oraclePdf      = $pdfRecord
    pageCount      = $pageCount
    paragraphCount = $total
    sections       = $sections
    fontUsage      = $fontUsage
    paragraphs     = $paragraphs.ToArray()
    notes          = @(
      'Positions are points relative to the page area top-left (Word object model).'
      'CSS px = pt * 4/3 at 96 DPI and 100% zoom.'
      'Legacy paragraph anchors use a collapsed range at the paragraph start; this can be a logical position rather than a laid-out glyph position.'
      'firstCharacterSelection (with -WithCharacterAnchors) is an optional first-character coordinate, not an ink box.'
      'fontPolicy=host: comparisons are only valid on a machine with the same font set.'
    )
  }

  $manifestPath = Join-Path $caseDir 'oracle.json'
  # UTF-8 without BOM: consumers parse this as JSON, and a BOM breaks JSON.parse.
  $json = $manifest | ConvertTo-Json -Depth 8
  [System.IO.File]::WriteAllText($manifestPath, $json, (New-Object System.Text.UTF8Encoding($false)))
  Write-Output ('recorded: {0} (pages={1}, paragraphs={2}, fonts={3})' -f $manifestPath, $pageCount, $total, $fontUsage.Count)
}
finally {
  if ($doc) { $doc.Close(0) | Out-Null }
  if ($word) { $word.Quit() | Out-Null }
  Remove-Item -LiteralPath $tempDocx -Force -ErrorAction SilentlyContinue
  [System.Runtime.InteropServices.Marshal]::ReleaseComObject($word) | Out-Null
  [GC]::Collect()
}
