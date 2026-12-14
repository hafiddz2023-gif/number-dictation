param([switch]$NoBrowser)

$ErrorActionPreference = 'Stop'

$root = Split-Path -Parent $MyInvocation.MyCommand.Path
$port = 8765
$listener = $null

while (-not $listener) {
  $candidate = New-Object System.Net.HttpListener
  $candidate.Prefixes.Add("http://localhost:$port/")
  try {
    $candidate.Start()
    $listener = $candidate
  } catch {
    try { $candidate.Close() } catch { }
    $port++
    if ($port -gt 8795) {
      Write-Host "Could not start a local web server." -ForegroundColor Red
      Write-Host "Please close other apps that use ports 8765-8795 and try again."
      Read-Host "Press Enter to exit"
      exit 1
    }
  }
}

$url = "http://localhost:$port/"
$mime = @{
  '.html' = 'text/html; charset=utf-8'
  '.htm'  = 'text/html; charset=utf-8'
  '.css'  = 'text/css; charset=utf-8'
  '.js'   = 'application/javascript; charset=utf-8'
  '.json' = 'application/json; charset=utf-8'
  '.svg'  = 'image/svg+xml'
  '.png'  = 'image/png'
  '.jpg'  = 'image/jpeg'
  '.ico'  = 'image/x-icon'
  '.md'   = 'text/plain; charset=utf-8'
  '.txt'  = 'text/plain; charset=utf-8'
}

function Start-AppBrowser {
  param([string]$Url)
  $candidates = @(
    "$env:ProgramFiles\Google\Chrome\Application\chrome.exe",
    "${env:ProgramFiles(x86)}\Google\Chrome\Application\chrome.exe",
    "$env:LocalAppData\Google\Chrome\Application\chrome.exe",
    "$env:ProgramFiles\Microsoft\Edge\Application\msedge.exe",
    "${env:ProgramFiles(x86)}\Microsoft\Edge\Application\msedge.exe",
    "$env:LocalAppData\Microsoft\Edge\Application\msedge.exe"
  )
  foreach ($browser in $candidates) {
    if (Test-Path -LiteralPath $browser) {
      Start-Process -FilePath $browser -ArgumentList @("--app=$Url", "--window-size=1440,940")
      return
    }
  }
  Start-Process $Url
}

if (-not $NoBrowser) {
  Start-AppBrowser -Url $url
}

Write-Host ""
Write-Host "Number Dictation is running at:" -ForegroundColor Green
Write-Host "  $url" -ForegroundColor Cyan
Write-Host ""
Write-Host "Keep this window open while using the app."
Write-Host "Close this window to stop the local server."
Write-Host ""

try {
  while ($listener.IsListening) {
    $context = $listener.GetContext()
    $request = $context.Request
    $response = $context.Response
    try {
      if ($request.HttpMethod -ne 'GET' -and $request.HttpMethod -ne 'HEAD') {
        $response.StatusCode = 405
        $response.Close()
        continue
      }

      $relative = [System.Uri]::UnescapeDataString($request.Url.AbsolutePath.TrimStart([char]'/'))
      if ([string]::IsNullOrWhiteSpace($relative)) { $relative = 'index.html' }

      $rootFull = [System.IO.Path]::GetFullPath($root).TrimEnd('\') + '\'
      $full = [System.IO.Path]::GetFullPath((Join-Path $root $relative))
      if (-not $full.StartsWith($rootFull, [System.StringComparison]::OrdinalIgnoreCase)) {
        $response.StatusCode = 403
        $response.Close()
        continue
      }
      if (-not (Test-Path -LiteralPath $full -PathType Leaf)) {
        $response.StatusCode = 404
        $response.Close()
        continue
      }

      $extension = [System.IO.Path]::GetExtension($full).ToLowerInvariant()
      $contentType = $mime[$extension]
      if (-not $contentType) { $contentType = 'application/octet-stream' }

      $bytes = [System.IO.File]::ReadAllBytes($full)
      $response.ContentType = $contentType
      $response.Headers.Add('Cache-Control', 'no-store, no-cache')
      $response.ContentLength64 = $bytes.Length
      if ($request.HttpMethod -eq 'GET') {
        $response.OutputStream.Write($bytes, 0, $bytes.Length)
      }
      $response.OutputStream.Close()
    } catch {
      try {
        $response.StatusCode = 500
        $response.Close()
      } catch { }
    }
  }
} finally {
  try { $listener.Stop(); $listener.Close() } catch { }
}
