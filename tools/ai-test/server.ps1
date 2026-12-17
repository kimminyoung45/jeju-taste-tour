# Local test server for the AI recommendation slot (ASCII only on purpose).
# - serves the app from the repo root
# - answers /config.js with a TEST config (AI on, endpoint /recommend); the real config.js is untouched
# - POST /recommend: saves the request in queue/<id>.req.json and waits for queue/<id>.res.json
#   (a helper that plays the AI writes that file)
param([int]$Port = 8780, [int]$WaitSec = 150, [string]$QueueDir = '')
$ErrorActionPreference = 'Stop'
$Root = (Resolve-Path (Join-Path $PSScriptRoot '..\..')).Path
$Queue = if ($QueueDir) { $QueueDir } else { Join-Path $PSScriptRoot 'queue' }
New-Item -ItemType Directory -Force $Queue | Out-Null
Get-ChildItem $Queue -File -ErrorAction SilentlyContinue | Remove-Item -Force
$utf8 = New-Object Text.UTF8Encoding($false)
$mime = @{ '.html'='text/html; charset=utf-8'; '.js'='application/javascript; charset=utf-8'; '.json'='application/json; charset=utf-8'; '.md'='text/plain; charset=utf-8'; '.css'='text/css; charset=utf-8'; '.png'='image/png'; '.svg'='image/svg+xml'; '.ico'='image/x-icon' }
$testConfig = "window.AI_CONFIG = Object.freeze({ enabled: true, endpoint: '/recommend', model: '', timeoutMs: 120000, systemPromptPath: 'prompts/system-prompt.md' });"

function Send($ctx, [int]$code, [string]$type, [byte[]]$bytes) {
  try {
    $r = $ctx.Response; $r.StatusCode = $code; $r.ContentType = $type
    $r.Headers.Add('Cache-Control', 'no-store')
    $r.ContentLength64 = $bytes.Length; $r.OutputStream.Write($bytes, 0, $bytes.Length); $r.Close()
  } catch { }
}
function SendText($ctx, [int]$code, [string]$type, [string]$text) { Send $ctx $code $type ($utf8.GetBytes($text)) }

$listener = New-Object Net.HttpListener
$listener.Prefixes.Add("http://localhost:$Port/")
$listener.Start()
Write-Host "AI test server ready: http://localhost:$Port/   (queue: $Queue)"
$pending = @{}
$task = $listener.GetContextAsync()
while ($true) {
  if ($task.Wait(200)) {
    $ctx = $task.Result; $task = $listener.GetContextAsync()
    try {
      $path = [Uri]::UnescapeDataString($ctx.Request.Url.AbsolutePath)
      if ($ctx.Request.HttpMethod -eq 'POST' -and $path -eq '/recommend') {
        $sr = New-Object IO.StreamReader($ctx.Request.InputStream, $utf8); $body = $sr.ReadToEnd(); $sr.Close()
        $id = [Guid]::NewGuid().ToString('N').Substring(0, 8)
        [IO.File]::WriteAllText((Join-Path $Queue "$id.req.json"), $body, $utf8)
        $pending[$id] = @{ ctx = $ctx; start = Get-Date }
        Write-Host "[$(Get-Date -Format HH:mm:ss)] request $id received, waiting for the AI helper"
      }
      elseif ($path -eq '/config.js') { SendText $ctx 200 $mime['.js'] $testConfig }
      elseif ($ctx.Request.HttpMethod -eq 'GET') {
        if ($path -eq '/') { $path = '/index.html' }
        $file = [IO.Path]::GetFullPath((Join-Path $Root $path.TrimStart('/')))
        $blocked = $file.StartsWith((Join-Path $Root 'tools')) -or $file.StartsWith((Join-Path $Root '.git'))
        if ($file.StartsWith($Root) -and -not $blocked -and (Test-Path $file -PathType Leaf)) {
          $ext = [IO.Path]::GetExtension($file).ToLower(); $type = $mime[$ext]; if (-not $type) { $type = 'application/octet-stream' }
          Send $ctx 200 $type ([IO.File]::ReadAllBytes($file))
        } else { SendText $ctx 404 'text/plain; charset=utf-8' 'not found' }
      }
      else { SendText $ctx 405 'text/plain; charset=utf-8' 'method not allowed' }
    } catch { Write-Host "error: $($_.Exception.Message)"; try { $ctx.Response.Abort() } catch { } }
  }
  foreach ($id in @($pending.Keys)) {
    $res = Join-Path $Queue "$id.res.json"; $p = $pending[$id]
    if (Test-Path $res) {
      $text = $null
      try { $text = [IO.File]::ReadAllText($res, $utf8); [void]($text | ConvertFrom-Json) } catch { $text = $null }
      if ($text) { SendText $p.ctx 200 $mime['.json'] $text; $pending.Remove($id); Write-Host "[$(Get-Date -Format HH:mm:ss)] request $id answered" }
    }
    elseif (((Get-Date) - $p.start).TotalSeconds -gt $WaitSec) {
      SendText $p.ctx 504 'text/plain; charset=utf-8' 'AI helper did not answer in time'; $pending.Remove($id); Write-Host "request $id timed out"
    }
  }
}
