#requires -Version 5.1
<#
.SYNOPSIS
  Record Word oracles for a directory of DOCX files, with a per-file watchdog.

.DESCRIPTION
  Recording one document at a time is not enough at corpus scale: Word hangs on
  malformed files, and one hung COM call stalls the whole batch. This wrapper
  runs the single-document recorder as a child process, kills it (and Word) when
  it exceeds -TimeoutSec, logs the failure and moves on. Resumable: existing
  oracle.json files are skipped unless -Force.

.EXAMPLE
  powershell -File tools/word-oracle/record-corpus.ps1 -Dir output/corpus/napierone -Limit 20
#>
[CmdletBinding()]
param(
  [Parameter(Mandatory = $true)][string]$Dir,
  [string]$OutDir = "tests/fidelity-corpus/oracles",
  [int]$TimeoutSec = 120,
  [int]$Limit = 0,
  [int]$Shard = 0,
  [int]$Shards = 1,
  [switch]$Watch,
  [switch]$Force
)

$ErrorActionPreference = "Stop"
$recorder = Join-Path $PSScriptRoot "record-word-oracle.ps1"
$ok = 0; $skipped = 0; $timedOut = 0; $failed = 0
$log = Join-Path (Split-Path -Parent $PSScriptRoot) "..\output\corpus\record-log.txt"
New-Item -ItemType Directory -Force -Path (Split-Path -Parent $log) | Out-Null

# -Watch keeps re-scanning the directory so workers can run while the fetcher is
# still downloading; it stops after three consecutive passes with nothing new.
$emptyPasses = 0
do {
$all = Get-ChildItem -LiteralPath $Dir -Filter *.docx -File | Sort-Object Name
# Sharding lets several workers share one directory without recording the same
# document twice; each worker takes index % Shards == Shard.
$files = if ($Shards -gt 1) { $all | Where-Object { ($all.IndexOf($_)) % $Shards -eq $Shard } } else { $all }
$pending = @($files | Where-Object { -not (Test-Path (Join-Path $OutDir (Join-Path $_.BaseName "oracle.json"))) })
if ($pending.Count -eq 0) { $emptyPasses++ } else { $emptyPasses = 0 }
if ($Limit -gt 0) { $pending = $pending | Select-Object -First $Limit }

foreach ($file in $pending) {
  $caseId = $file.BaseName
  $target = Join-Path $OutDir (Join-Path $caseId "oracle.json")
  if ((Test-Path $target) -and -not $Force) { $skipped++; continue }

  $psi = Start-Process -FilePath "powershell" -ArgumentList @(
    "-NoProfile", "-ExecutionPolicy", "Bypass", "-File", $recorder,
    "-Docx", $file.FullName, "-OutDir", $OutDir, "-CaseId", $caseId
  ) -PassThru -WindowStyle Hidden

  $finished = $psi.WaitForExit($TimeoutSec * 1000)
  if (-not $finished) {
    try { Stop-Process -Id $psi.Id -Force -ErrorAction SilentlyContinue } catch {}
    Get-Process WINWORD -ErrorAction SilentlyContinue | Stop-Process -Force -ErrorAction SilentlyContinue
    Remove-Item "HKCU:\Software\Microsoft\Office\16.0\Word\Resiliency" -Recurse -Force -ErrorAction SilentlyContinue
    $timedOut++
    Add-Content -LiteralPath $log -Value ("TIMEOUT {0}" -f $caseId)
    continue
  }

  if (Test-Path $target) {
    $ok++
  } else {
    $failed++
    Add-Content -LiteralPath $log -Value ("FAILED {0}" -f $caseId)
  }
  if ((($ok + $failed + $timedOut) % 10) -eq 0) {
    Write-Output ("progress: ok={0} skipped={1} timeout={2} failed={3}" -f $ok, $skipped, $timedOut, $failed)
  }
}

if ($Watch -and $emptyPasses -lt 3) { Start-Sleep -Seconds 20 }
} while ($Watch -and $emptyPasses -lt 3)

Write-Output ("done: ok={0} skipped={1} timeout={2} failed={3} pending={4}" -f $ok, $skipped, $timedOut, $failed, $pending.Count)
