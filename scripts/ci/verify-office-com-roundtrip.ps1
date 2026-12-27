#requires -Version 5.1
<#
.SYNOPSIS
  Timeout-protected Microsoft Office 16.0 COM round-trip verifier for DOCX, XLSX, and PPTX.

.DESCRIPTION
  Reads a JSON manifest of Office files, opens each file read-only with alerts disabled in
  real Word/Excel/PowerPoint COM, runs Excel full rebuild calculation when requested, checks
  Word/Excel/PowerPoint metadata and cell CVErr error codes, writes structured JSON to -OutJson,
  and guarantees strict cleanup so zero orphaned WINWORD/EXCEL/POWERPNT processes remain.

  Always exits 0 even if individual files fail to open (recording openOk: false and the exact
  COM error string in -OutJson) so the Node benchmark evaluator can score them accurately.

.EXAMPLE
  powershell.exe -NoProfile -NonInteractive -ExecutionPolicy Bypass -File scripts/ci/verify-office-com-roundtrip.ps1 -ManifestPath manifest.json -OutJson result.json -TimeoutSeconds 120
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)]
  [string]$ManifestPath,

  [Parameter(Mandatory = $true)]
  [string]$OutJson,

  [int]$TimeoutSeconds = 120,

  [switch]$InternalWorker
)

Set-StrictMode -Version Latest
$ErrorActionPreference = "Stop"

function Write-Utf8Json {
  param(
    [Parameter(Mandatory = $true)][string]$Path,
    [Parameter(Mandatory = $true)]$Data
  )
  $full = [System.IO.Path]::GetFullPath($Path)
  $parent = [System.IO.Path]::GetDirectoryName($full)
  if ($parent -and -not (Test-Path -LiteralPath $parent)) {
    New-Item -ItemType Directory -Path $parent -Force | Out-Null
  }
  $json = $Data | ConvertTo-Json -Depth 12
  $encoding = New-Object System.Text.UTF8Encoding($false)
  [System.IO.File]::WriteAllText($full, $json, $encoding)
}

function Get-OfficeProcessIds {
  $ids = New-Object 'System.Collections.Generic.HashSet[int]'
  foreach ($name in @("WINWORD", "EXCEL", "POWERPNT")) {
    try {
      $procs = Get-Process -Name $name -ErrorAction SilentlyContinue
      if ($procs) {
        foreach ($p in $procs) {
          [void]$ids.Add([int]$p.Id)
        }
      }
    } catch {
      # Ignore process query errors
    }
  }
  return $ids
}

function Stop-NewOfficeProcesses {
  param(
    [Parameter(Mandatory = $true)]$BaselineIds
  )
  foreach ($name in @("WINWORD", "EXCEL", "POWERPNT")) {
    try {
      $procs = Get-Process -Name $name -ErrorAction SilentlyContinue
      if ($procs) {
        foreach ($p in $procs) {
          if (-not $BaselineIds.Contains([int]$p.Id)) {
            try {
              Stop-Process -Id $p.Id -Force -ErrorAction SilentlyContinue
            } catch {
              # Best-effort cleanup
            }
          }
        }
      }
    } catch {
      # Ignore
    }
  }
}

function Release-ComObjectSafe {
  param($Obj)
  if ($null -ne $Obj) {
    try {
      if ([System.Runtime.InteropServices.Marshal]::IsComObject($Obj)) {
        [void][System.Runtime.InteropServices.Marshal]::ReleaseComObject($Obj)
      }
    } catch {
      # Ignore release failures
    }
  }
}

function Invoke-GcCleanup {
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
  [GC]::Collect()
  [GC]::WaitForPendingFinalizers()
}

function Test-ComProgId {
  param([Parameter(Mandatory = $true)][string]$ProgId)
  try {
    $type = [Type]::GetTypeFromProgID($ProgId, $false)
    return ($null -ne $type)
  } catch {
    return $false
  }
}

function Get-ExcelErrorText {
  param($Value)
  if ($null -eq $Value) { return $null }
  if ($Value -is [int] -or $Value -is [long]) {
    switch ([int]$Value) {
      -2146826288 { return "#NULL!" }
      -2146826281 { return "#DIV/0!" }
      -2146826273 { return "#VALUE!" }
      -2146826265 { return "#REF!" }
      -2146826259 { return "#NAME?" }
      -2146826252 { return "#NUM!" }
      -2146826246 { return "#N/A" }
      -2146826245 { return "#GETTING_DATA" }
      default { return $null }
    }
  }
  return $null
}

function Format-TextSample {
  param(
    [string]$Text,
    [int]$MaxLength = 400
  )
  if ([string]::IsNullOrEmpty($Text)) { return "" }
  $clean = ($Text -replace "[\x00-\x08\x0B\x0C\x0E-\x1F\x07]", " ") -replace "\s+", " "
  $clean = $clean.Trim()
  if ($clean.Length -gt $MaxLength) {
    return $clean.Substring(0, $MaxLength)
  }
  return $clean
}

function Get-ObjectPropertyValue {
  param(
    $Obj,
    [string]$Name,
    $Default = $null
  )
  if ($null -eq $Obj) { return $Default }
  $prop = $Obj.PSObject.Properties[$Name]
  if ($null -eq $prop) { return $Default }
  return $prop.Value
}

if (-not (Test-Path -LiteralPath $ManifestPath)) {
  Write-Error "Manifest file not found: $ManifestPath"
  exit 2
}

if ($TimeoutSeconds -lt 5) {
  $TimeoutSeconds = 5
}

$resolvedManifest = (Resolve-Path -LiteralPath $ManifestPath).Path
$resolvedOut = [System.IO.Path]::GetFullPath($OutJson)

# Watchdog parent mode: spawn isolated PowerShell child so blocked COM calls cannot hang past -TimeoutSeconds
if (-not $InternalWorker) {
  $baselinePids = Get-OfficeProcessIds
  $selfPath = $PSCommandPath
  $argsList = @(
    "-NoProfile",
    "-NonInteractive",
    "-ExecutionPolicy", "Bypass",
    "-File", ('"' + $selfPath + '"'),
    "-ManifestPath", ('"' + $resolvedManifest + '"'),
    "-OutJson", ('"' + $resolvedOut + '"'),
    "-TimeoutSeconds", "$TimeoutSeconds",
    "-InternalWorker"
  )

  $psi = New-Object System.Diagnostics.ProcessStartInfo
  $psi.FileName = (Get-Command powershell.exe -ErrorAction Stop).Source
  $psi.Arguments = [string]::Join(" ", $argsList)
  $psi.UseShellExecute = $false
  $psi.CreateNoWindow = $true
  $psi.RedirectStandardOutput = $true
  $psi.RedirectStandardError = $true

  $proc = New-Object System.Diagnostics.Process
  $proc.StartInfo = $psi
  [void]$proc.Start()
  $exited = $proc.WaitForExit($TimeoutSeconds * 1000)

  if (-not $exited) {
    try { $proc.Kill() } catch {}
    Start-Sleep -Milliseconds 300
    Stop-NewOfficeProcesses -BaselineIds $baselinePids
    $timeoutPayload = [ordered]@{
      ok = $false
      officeAvailable = (Test-ComProgId "Word.Application") -or (Test-ComProgId "Excel.Application") -or (Test-ComProgId "PowerPoint.Application")
      timedOut = $true
      timeoutSeconds = $TimeoutSeconds
      checkedAt = [DateTime]::UtcNow.ToString("o")
      error = "COM verification worker timed out after $TimeoutSeconds seconds."
      results = @()
    }
    Write-Utf8Json -Path $resolvedOut -Data $timeoutPayload
    exit 0
  }

  # Wait briefly for COM servers to finish shutting down, then clean up only newly spawned orphans
  Start-Sleep -Milliseconds 400
  Stop-NewOfficeProcesses -BaselineIds $baselinePids

  if (-not (Test-Path -LiteralPath $resolvedOut)) {
    $stderr = ""
    try { $stderr = $proc.StandardError.ReadToEnd() } catch {}
    $fallbackPayload = [ordered]@{
      ok = $false
      officeAvailable = $false
      timedOut = $false
      checkedAt = [DateTime]::UtcNow.ToString("o")
      error = "COM worker exited ($($proc.ExitCode)) without writing OutJson. $stderr".Trim()
      results = @()
    }
    Write-Utf8Json -Path $resolvedOut -Data $fallbackPayload
  }

  exit 0
}

# ---------------- Internal COM Worker ----------------
$baselineWorkerPids = Get-OfficeProcessIds
$wordAvailable = Test-ComProgId "Word.Application"
$excelAvailable = Test-ComProgId "Excel.Application"
$pptAvailable = Test-ComProgId "PowerPoint.Application"
$officeAvailable = $wordAvailable -or $excelAvailable -or $pptAvailable

$rawManifest = [System.IO.File]::ReadAllText($resolvedManifest, [System.Text.Encoding]::UTF8)
$manifest = $rawManifest | ConvertFrom-Json
$items = @()
$rawItems = Get-ObjectPropertyValue -Obj $manifest -Name "items"
if ($null -ne $rawItems) {
  $items = @($rawItems)
}

$results = New-Object 'System.Collections.Generic.List[object]'
$wordItems = New-Object 'System.Collections.Generic.List[object]'
$excelItems = New-Object 'System.Collections.Generic.List[object]'
$pptItems = New-Object 'System.Collections.Generic.List[object]'

foreach ($item in $items) {
  $fmt = ([string](Get-ObjectPropertyValue -Obj $item -Name "format" -Default "")).ToLowerInvariant()
  switch ($fmt) {
    "docx" { $wordItems.Add($item) }
    "xlsx" { $excelItems.Add($item) }
    "pptx" { $pptItems.Add($item) }
    default {
      $results.Add([ordered]@{
        id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        format = $fmt
        path = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
        openOk = $false
        error = "Unsupported COM format: $fmt"
        details = $null
      })
    }
  }
}

$missing = [Type]::Missing

# ---- Word verification ----
if ($wordItems.Count -gt 0) {
  if (-not $wordAvailable) {
    foreach ($item in $wordItems) {
      $results.Add([ordered]@{
        id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        format = "docx"
        path = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
        openOk = $false
        error = "OFFICE_COM_UNAVAILABLE: Word.Application is not registered."
        details = $null
      })
    }
  } else {
    $wordApp = $null
    try {
      $wordApp = New-Object -ComObject Word.Application
      $wordApp.Visible = $false
      $wordApp.DisplayAlerts = 0
      try { $wordApp.AutomationSecurity = 3 } catch {}

      foreach ($item in $wordItems) {
        $id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        $itemPath = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
        $doc = $null
        $content = $null
        $paragraphs = $null
        $tables = $null
        try {
          if (-not (Test-Path -LiteralPath $itemPath)) {
            throw "File not found: $itemPath"
          }
          $fullPath = (Resolve-Path -LiteralPath $itemPath).Path
          $doc = $wordApp.Documents.Open(
            $fullPath,
            $false,   # ConfirmConversions
            $true,    # ReadOnly
            $false    # AddToRecentFiles
          )
          $paragraphs = $doc.Paragraphs
          $tables = $doc.Tables
          $content = $doc.Content
          $paraCount = [int]$paragraphs.Count
          $tableCount = [int]$tables.Count
          $textSample = Format-TextSample -Text ([string]$content.Text) -MaxLength 500
          $results.Add([ordered]@{
            id = $id
            format = "docx"
            path = $itemPath
            openOk = $true
            error = $null
            details = [ordered]@{
              paragraphCount = $paraCount
              tableCount = $tableCount
              textSample = $textSample
            }
          })
        } catch {
          $results.Add([ordered]@{
            id = $id
            format = "docx"
            path = $itemPath
            openOk = $false
            error = $_.Exception.Message
            details = $null
          })
        } finally {
          Release-ComObjectSafe $content
          Release-ComObjectSafe $tables
          Release-ComObjectSafe $paragraphs
          if ($null -ne $doc) {
            try { $noSave = 0; $doc.Close([ref]$noSave) } catch { try { $doc.Close($false) } catch {} }
            Release-ComObjectSafe $doc
          }
        }
      }
    } catch {
      $initErr = $_.Exception.Message
      foreach ($item in $wordItems) {
        $id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        $already = $false
        foreach ($r in $results) {
          if ($r.id -eq $id) { $already = $true; break }
        }
        if (-not $already) {
          $results.Add([ordered]@{
            id = $id
            format = "docx"
            path = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
            openOk = $false
            error = "Word COM initialization failed: $initErr"
            details = $null
          })
        }
      }
    } finally {
      if ($null -ne $wordApp) {
        try { $noSaveQuit = 0; $wordApp.Quit([ref]$noSaveQuit) } catch { try { $wordApp.Quit() } catch {} }
        Release-ComObjectSafe $wordApp
      }
      Invoke-GcCleanup
    }
  }
}

# ---- Excel verification ----
if ($excelItems.Count -gt 0) {
  if (-not $excelAvailable) {
    foreach ($item in $excelItems) {
      $results.Add([ordered]@{
        id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        format = "xlsx"
        path = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
        openOk = $false
        error = "OFFICE_COM_UNAVAILABLE: Excel.Application is not registered."
        details = $null
      })
    }
  } else {
    $excelApp = $null
    try {
      $excelApp = New-Object -ComObject Excel.Application
      $excelApp.Visible = $false
      $excelApp.DisplayAlerts = $false
      try { $excelApp.AskToUpdateLinks = $false } catch {}
      try { $excelApp.EnableEvents = $false } catch {}
      try { $excelApp.AutomationSecurity = 3 } catch {}

      foreach ($item in $excelItems) {
        $id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        $itemPath = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
        $workbooks = $null
        $wb = $null
        $sheets = $null
        try {
          if (-not (Test-Path -LiteralPath $itemPath)) {
            throw "File not found: $itemPath"
          }
          $fullPath = (Resolve-Path -LiteralPath $itemPath).Path
          $workbooks = $excelApp.Workbooks
          $wb = $workbooks.Open(
            $fullPath,
            0,        # UpdateLinks
            $true     # ReadOnly
          )

          $excelApp.CalculateFullRebuild()

          $sheets = $wb.Worksheets
          $sheetCount = [int]$sheets.Count
          $sheetNames = New-Object 'System.Collections.Generic.List[string]'
          for ($si = 1; $si -le $sheetCount; $si++) {
            $wsTmp = $null
            try {
              $wsTmp = $sheets.Item($si)
              $sheetNames.Add([string]$wsTmp.Name)
            } finally {
              Release-ComObjectSafe $wsTmp
            }
          }

          $cellResults = New-Object 'System.Collections.Generic.List[object]'
          $excelCells = Get-ObjectPropertyValue -Obj $item -Name "excelCells"
          if ($null -ne $excelCells) {
            foreach ($cellSpec in @($excelCells)) {
              $sheetRef = Get-ObjectPropertyValue -Obj $cellSpec -Name "sheet"
              $cellRef = [string](Get-ObjectPropertyValue -Obj $cellSpec -Name "cell" -Default "")
              $ws = $null
              $rng = $null
              try {
                $ws = $sheets.Item($sheetRef)
                $rng = $ws.Range($cellRef)
                $val2 = $rng.Value2
                $displayText = [string]$rng.Text
                $formula = [string]$rng.Formula
                $errText = Get-ExcelErrorText -Value $val2
                $isErr = ($null -ne $errText)
                $errCode = $null
                if ($isErr) {
                  $errCode = [int]$val2
                }
                $jsonValue = $val2
                if ($isErr) {
                  $jsonValue = $errText
                }
                $cellResults.Add([ordered]@{
                  sheet = [string]$sheetRef
                  cell = $cellRef
                  value = $jsonValue
                  text = $displayText
                  formula = $formula
                  isError = $isErr
                  errorCode = $errCode
                  errorText = $errText
                })
              } catch {
                $cellResults.Add([ordered]@{
                  sheet = [string]$sheetRef
                  cell = $cellRef
                  value = $null
                  text = $null
                  formula = $null
                  isError = $true
                  errorCode = $null
                  errorText = $_.Exception.Message
                })
              } finally {
                Release-ComObjectSafe $rng
                Release-ComObjectSafe $ws
              }
            }
          }

          $results.Add([ordered]@{
            id = $id
            format = "xlsx"
            path = $itemPath
            openOk = $true
            error = $null
            details = [ordered]@{
              sheetCount = $sheetCount
              sheetNames = $sheetNames.ToArray()
              cells = $cellResults.ToArray()
            }
          })
        } catch {
          $results.Add([ordered]@{
            id = $id
            format = "xlsx"
            path = $itemPath
            openOk = $false
            error = $_.Exception.Message
            details = $null
          })
        } finally {
          Release-ComObjectSafe $sheets
          if ($null -ne $wb) {
            try { $wb.Close($false) } catch {}
            Release-ComObjectSafe $wb
          }
          Release-ComObjectSafe $workbooks
        }
      }
    } catch {
      $initErr = $_.Exception.Message
      foreach ($item in $excelItems) {
        $id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        $already = $false
        foreach ($r in $results) {
          if ($r.id -eq $id) { $already = $true; break }
        }
        if (-not $already) {
          $results.Add([ordered]@{
            id = $id
            format = "xlsx"
            path = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
            openOk = $false
            error = "Excel COM initialization failed: $initErr"
            details = $null
          })
        }
      }
    } finally {
      if ($null -ne $excelApp) {
        try { $excelApp.Quit() } catch {}
        Release-ComObjectSafe $excelApp
      }
      Invoke-GcCleanup
    }
  }
}

# ---- PowerPoint verification ----
if ($pptItems.Count -gt 0) {
  if (-not $pptAvailable) {
    foreach ($item in $pptItems) {
      $results.Add([ordered]@{
        id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        format = "pptx"
        path = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
        openOk = $false
        error = "OFFICE_COM_UNAVAILABLE: PowerPoint.Application is not registered."
        details = $null
      })
    }
  } else {
    $pptApp = $null
    try {
      $pptApp = New-Object -ComObject PowerPoint.Application
      try { $pptApp.DisplayAlerts = 1 } catch {} # ppAlertsNone = 1
      try { $pptApp.AutomationSecurity = 3 } catch {}

      foreach ($item in $pptItems) {
        $id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        $itemPath = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
        $presentations = $null
        $pres = $null
        $slides = $null
        try {
          if (-not (Test-Path -LiteralPath $itemPath)) {
            throw "File not found: $itemPath"
          }
          $fullPath = (Resolve-Path -LiteralPath $itemPath).Path
          $presentations = $pptApp.Presentations
          # ReadOnly = msoTrue (-1), Untitled = msoFalse (0), WithWindow = msoFalse (0)
          $pres = $presentations.Open($fullPath, -1, 0, 0)
          $slides = $pres.Slides
          $slideCount = [int]$slides.Count
          $totalShapes = 0
          $notesBuilder = New-Object System.Text.StringBuilder
          $textBuilder = New-Object System.Text.StringBuilder

          for ($si = 1; $si -le $slideCount; $si++) {
            $slide = $null
            $shapes = $null
            $notesPage = $null
            $notesShapes = $null
            try {
              $slide = $slides.Item($si)
              $shapes = $slide.Shapes
              $sc = [int]$shapes.Count
              $totalShapes += $sc
              for ($hi = 1; $hi -le $sc; $hi++) {
                $shp = $null
                $tf = $null
                $tr = $null
                try {
                  $shp = $shapes.Item($hi)
                  if ($shp.HasTextFrame -ne 0) {
                    $tf = $shp.TextFrame
                    if ($tf.HasText -ne 0) {
                      $tr = $tf.TextRange
                      $txt = [string]$tr.Text
                      if ($txt -and $textBuilder.Length -lt 500) {
                        [void]$textBuilder.Append($txt).Append(" ")
                      }
                    }
                  }
                } catch {
                  # Ignore non-text shapes
                } finally {
                  Release-ComObjectSafe $tr
                  Release-ComObjectSafe $tf
                  Release-ComObjectSafe $shp
                }
              }

              try {
                $notesPage = $slide.NotesPage
                $notesShapes = $notesPage.Shapes
                $nCount = [int]$notesShapes.Count
                for ($ni = 1; $ni -le $nCount; $ni++) {
                  $nShp = $null
                  $nTf = $null
                  $nTr = $null
                  try {
                    $nShp = $notesShapes.Item($ni)
                    if ($nShp.HasTextFrame -ne 0) {
                      $nTf = $nShp.TextFrame
                      if ($nTf.HasText -ne 0) {
                        $nTr = $nTf.TextRange
                        $nTxt = [string]$nTr.Text
                        # Skip slide number placeholder values like "1"
                        if ($nTxt -and $nTxt.Trim() -ne [string]$si -and $notesBuilder.Length -lt 500) {
                          [void]$notesBuilder.Append($nTxt).Append(" ")
                        }
                      }
                    }
                  } catch {
                  } finally {
                    Release-ComObjectSafe $nTr
                    Release-ComObjectSafe $nTf
                    Release-ComObjectSafe $nShp
                  }
                }
              } catch {
                # Slide may have no notes page
              }
            } finally {
              Release-ComObjectSafe $notesShapes
              Release-ComObjectSafe $notesPage
              Release-ComObjectSafe $shapes
              Release-ComObjectSafe $slide
            }
          }

          $results.Add([ordered]@{
            id = $id
            format = "pptx"
            path = $itemPath
            openOk = $true
            error = $null
            details = [ordered]@{
              slideCount = $slideCount
              shapeCount = $totalShapes
              textSample = Format-TextSample -Text $textBuilder.ToString() -MaxLength 500
              speakerNotesSample = Format-TextSample -Text $notesBuilder.ToString() -MaxLength 500
            }
          })
        } catch {
          $results.Add([ordered]@{
            id = $id
            format = "pptx"
            path = $itemPath
            openOk = $false
            error = $_.Exception.Message
            details = $null
          })
        } finally {
          Release-ComObjectSafe $slides
          if ($null -ne $pres) {
            try { $pres.Close() } catch {}
            Release-ComObjectSafe $pres
          }
          Release-ComObjectSafe $presentations
        }
      }
    } catch {
      $initErr = $_.Exception.Message
      foreach ($item in $pptItems) {
        $id = [string](Get-ObjectPropertyValue -Obj $item -Name "id" -Default "")
        $already = $false
        foreach ($r in $results) {
          if ($r.id -eq $id) { $already = $true; break }
        }
        if (-not $already) {
          $results.Add([ordered]@{
            id = $id
            format = "pptx"
            path = [string](Get-ObjectPropertyValue -Obj $item -Name "path" -Default "")
            openOk = $false
            error = "PowerPoint COM initialization failed: $initErr"
            details = $null
          })
        }
      }
    } finally {
      if ($null -ne $pptApp) {
        try { $pptApp.Quit() } catch {}
        Release-ComObjectSafe $pptApp
      }
      Invoke-GcCleanup
    }
  }
}

Start-Sleep -Milliseconds 250
Stop-NewOfficeProcesses -BaselineIds $baselineWorkerPids

$allOpenOk = $true
foreach ($r in $results) {
  if (-not $r.openOk) {
    $allOpenOk = $false
    break
  }
}

$outputPayload = [ordered]@{
  ok = $allOpenOk
  officeAvailable = $officeAvailable
  applications = [ordered]@{
    word = $wordAvailable
    excel = $excelAvailable
    powerpoint = $pptAvailable
  }
  timedOut = $false
  checkedAt = [DateTime]::UtcNow.ToString("o")
  results = $results.ToArray()
}

Write-Utf8Json -Path $resolvedOut -Data $outputPayload
exit 0
