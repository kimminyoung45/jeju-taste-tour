# Blocks until an unanswered request shows up in queue/, then prints its file path(s). ASCII only.
param([int]$MaxSec = 540, [string]$QueueDir = '')
$q = if ($QueueDir) { $QueueDir } else { Join-Path $PSScriptRoot 'queue' }
$end = (Get-Date).AddSeconds($MaxSec)
while ((Get-Date) -lt $end) {
  if (Test-Path (Join-Path $q 'stop')) { 'STOP'; exit 0 }
  $todo = Get-ChildItem $q -Filter '*.req.json' -ErrorAction SilentlyContinue | Where-Object { -not (Test-Path ($_.FullName -replace '\.req\.json$', '.res.json')) }
  if ($todo) { $todo | ForEach-Object { $_.FullName }; exit 0 }
  Start-Sleep -Milliseconds 500
}
'NONE'
