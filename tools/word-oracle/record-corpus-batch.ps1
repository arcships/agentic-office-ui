#requires -Version 5.1
<#
.SYNOPSIS
  Record Word oracles for many DOCX files with ONE persistent Word instance.

.DESCRIPTION
  record-word-oracle.ps1 starts Word per document (~3-5 s of pure startup) and
  record-corpus.ps1 wraps it with a watchdog (~20 s/doc). At corpus scale that is
  hours of wasted time, so this variant keeps Word open, opens each document in
  turn, and writes the same oracle.json schema. Word is recycled every -Recycle
  documents to shed leaks. A per-document try/catch keeps one bad file from
  stopping the batch; failures are appended to output/corpus/record-log.txt.

.EXAMPLE
  powershell -File tools/word-oracle/record-corpus-batch.ps1 -Dir output/corpus/napierone -Shard 0 -Shards 4
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$Dir,
  [string]$OutDir = "tests/fidelity-corpus/oracles",
  [int]$Shard = 0,
  [int]$Shards = 1,
  [int]$Recycle = 60,
[switch]$Watch
)

$ErrorActionPreference = "Stop"
# One log per shard: four workers appending to a single file contend on the
# handle and abort the run.
$log = Join-Path (Split-Path -Parent $PSScriptRoot) ("..\output\corpus\record-log-" + $Shard + ".txt")
New-Item -ItemType Directory -Force -Path (Split-Path -Parent $log) | Out-Null

function Get-Sha256([string]$path) {
  $sha = [System.Security.Cryptography.SHA256]::Create()
  try {
    $fs = [System.IO.File]::OpenRead($path)
    try { return ([BitConverter]::ToString($sha.ComputeHash($fs)) -replace "-", "").ToLowerInvariant() }
    finally { $fs.Dispose() }
  } finally { $sha.Dispose() }
}

$script:word = $null
$script:recordedSinceRecycle = 0
function Open-Word {
  # Word refuses COM activation for a while after a batch of hard kills
  # (0x800736b1 / 0x80070005). Killing every Office process and retrying a few
  # times clears it without an Office repair.
  for ($attempt = 1; $attempt -le 4; $attempt++) {
    try {
      $word = New-Object -ComObject Word.Application
      $word.Visible = $false
      $word.DisplayAlerts = 0
      return $word
    } catch {
      Get-Process WINWORD,EXCEL,POWERPNT -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
      Remove-Item "HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency" -Recurse -Force -ErrorAction SilentlyContinue
      Add-Content -LiteralPath $log -Value ("COM retry {0} shard {1}: {2}" -f $attempt, $Shard, $_.Exception.Message.Substring(0, [Math]::Min(80, $_.Exception.Message.Length)))
      Start-Sleep -Seconds (4 * $attempt)
    }
  }
  throw "Word COM activation failed after 4 attempts"
}
function Close-Word {
  if ($script:word) {
    try { $script:word.Quit() | Out-Null } catch {}
    try { [System.Runtime.InteropServices.Marshal]::ReleaseComObject($script:word) | Out-Null } catch {}
    $script:word = $null
    [GC]::Collect()
  }
}

$ok = 0; $failed = 0; $emptyPasses = 0
do {
  $all = Get-ChildItem -LiteralPath $Dir -Filter *.docx -File | Sort-Object Name
  $files = if ($Shards -gt 1) { $all | Where-Object { ($all.IndexOf($_)) % $Shards -eq $Shard } } else { $all }
  $pending = @($files | Where-Object { -not (Test-Path (Join-Path $OutDir (Join-Path $_.BaseName "oracle.json"))) })
  if ($pending.Count -eq 0) { $emptyPasses++ } else { $emptyPasses = 0 }

  foreach ($file in $pending) {
    $caseId = $file.BaseName
    $caseDir = Join-Path $OutDir $caseId
    New-Item -ItemType Directory -Force -Path $caseDir | Out-Null
    $temp = Join-Path $env:TEMP ("bp-" + [guid]::NewGuid().ToString("N") + ".docx")
    try {
      Copy-Item -LiteralPath $file.FullName -Destination $temp -Force
      Unblock-File -LiteralPath $temp
      if (-not $script:word) { $script:word = Open-Word }
      # Open writable: a read-only document refuses Repaginate and the pagination
      # statistics below with "document is locked". The temp copy is disposable.
      $doc = $script:word.Documents.Open($temp, $false, $false)
      try {
        # ComputeStatistics(2) paginates on demand; an explicit Repaginate is both
        # redundant and a source of lock errors.
        $pageCount = [int]$doc.ComputeStatistics(2)
        $sections = @()
        for ($i = 1; $i -le $doc.Sections.Count; $i++) {
          $ps2 = $doc.Sections.Item($i).PageSetup
          $sections += [ordered]@{
            index = $i
            widthPt = [math]::Round([double]$ps2.PageWidth, 3)
            heightPt = [math]::Round([double]$ps2.PageHeight, 3)
            topMarginPt = [math]::Round([double]$ps2.TopMargin, 3)
            bottomMarginPt = [math]::Round([double]$ps2.BottomMargin, 3)
            leftMarginPt = [math]::Round([double]$ps2.LeftMargin, 3)
            rightMarginPt = [math]::Round([double]$ps2.RightMargin, 3)
          }
        }
        $paragraphs = New-Object System.Collections.Generic.List[object]
        $total = $doc.Paragraphs.Count
        # One bulk read of the whole story instead of one COM round trip per
        # paragraph: Word separates paragraphs with \r, so the split order
        # matches the Paragraphs collection.
        $storyText = @([string]$doc.Content.Text -split "`r")
        # Enumerate the collection instead of Item($i): Word resolves Item(i) by
        # walking the list, so the indexed loop is O(n^2) and dominates runtime
        # on long documents.
        $i = 0
        foreach ($paragraph in $doc.Paragraphs) {
          $i++
          $range = $paragraph.Range
          $start = [int]$range.Start
          $probe = $doc.Range($start, $start)
          $text = if ($i - 1 -lt $storyText.Count) { $storyText[$i - 1] } else { "" }
          $entry = [ordered]@{ index = $i; text = ($text -replace "[\r\n\a]+$", "") }
          # Vertical position and page drive every metric; horizontal is
          # diagnostic only and costs a third of the round trips.
          try {
            $entry.page = [int]$probe.Information(3)
            $entry.yPt = [math]::Round([double]$probe.Information(6), 3)
          } catch { $entry.page = $null; $entry.yPt = $null }
          $paragraphs.Add($entry)
        }
        $manifest = [ordered]@{
          schemaVersion = 1
          caseId = $caseId
          provider = [ordered]@{ id = "microsoft-word-desktop"; displayName = "Microsoft Word Desktop"; version = [string]$script:word.Version; build = [string]$script:word.Build }
          environment = [ordered]@{ platform = "win32"; locale = (Get-Culture).Name; timezone = [System.TimeZoneInfo]::Local.Id; capturedAt = (Get-Date).ToUniversalTime().ToString("yyyy-MM-ddTHH:mm:ssZ"); fontPolicy = "host" }
          source = [ordered]@{ path = $file.Name; recordedPath = ($file.FullName -replace "\\", "/"); sha256 = (Get-Sha256 $file.FullName); bytes = $file.Length }
          oraclePdf = $null
          pageCount = $pageCount
          paragraphCount = $total
          sections = $sections
          paragraphs = $paragraphs.ToArray()
          notes = @("Positions are points relative to the page area top-left (Word object model).", "CSS px = pt * 4/3 at 96 DPI and 100% zoom.", "Paragraph anchors use a collapsed range at the paragraph start.", "fontPolicy=host: comparisons are only valid on a machine with the same font set.")
        }
        $json = $manifest | ConvertTo-Json -Depth 8
        # Write through a temp file and move into place: a killed worker must not
        # leave a truncated oracle.json behind.
        $target = Join-Path $caseDir "oracle.json"
        $tempJson = "$target.tmp"
        [System.IO.File]::WriteAllText($tempJson, $json, (New-Object System.Text.UTF8Encoding($false)))
        Move-Item -LiteralPath $tempJson -Destination $target -Force
        $ok++
      } finally {
        try { $doc.Close(0) | Out-Null } catch {}
      }
      $script:recordedSinceRecycle++
      if ($script:recordedSinceRecycle -ge $Recycle) { Close-Word; $script:recordedSinceRecycle = 0 }
    } catch {
      $failed++
      Add-Content -LiteralPath $log -Value ("FAILED {0}: {1}" -f $caseId, $_.Exception.Message.Substring(0, [Math]::Min(120, $_.Exception.Message.Length)))
      Close-Word
      Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
      Remove-Item "HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency" -Recurse -Force -ErrorAction SilentlyContinue
    } finally {
      Remove-Item -LiteralPath $temp -Force -ErrorAction SilentlyContinue
    }
    if (($ok + $failed) % 20 -eq 0) { Write-Output ("progress: ok={0} failed={1}" -f $ok, $failed) }
  }
  if ($Watch -and $emptyPasses -lt 3) { Start-Sleep -Seconds 20 }
} while ($Watch -and $emptyPasses -lt 3)

Close-Word
Write-Output ("done: ok={0} failed={1}" -f $ok, $failed)
