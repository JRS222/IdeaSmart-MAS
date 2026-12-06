<#
.SYNOPSIS
  Parts Management System (Web) - local launcher + intranet relay.

.DESCRIPTION
  The HTML app is a single file, but browsers block direct page-to-intranet
  fetches (CORS) even when you ARE on the intranet. This launcher fixes that:

    1. Serves Parts-Management-Web-v2.html at http://127.0.0.1:8765/
    2. Relays the app's read-only GET/POST calls to USPS intranet hosts
       (*.usps.gov) using Invoke-WebRequest with your Windows credentials -
       exactly how the original PowerShell app fetched data.

  Open the address it prints. Paste-HTML workflows keep working without it.

.PARAMETER Port
  Port to listen on (default 8765).

.PARAMETER HtmlFile
  HTML file to serve (default: Parts-Management-Web-v2.html next to this script).

.PARAMETER ExtraHosts
  Comma-separated extra hosts (beyond *.usps.gov) the relay may fetch, e.g.
  "myedac.intranet.local".

.PARAMETER NoBrowser
  Do not open the browser automatically.
#>
param(
    [int]$Port = 8765,
    [string]$HtmlFile = '',
    [string]$ExtraHosts = '',
    [switch]$NoBrowser
)
$ErrorActionPreference = 'Stop'

# Keep the console open on fatal errors when run by double-click.
trap {
    Write-Host ''
    Write-Host ("ERROR: " + $_.Exception.Message) -ForegroundColor Red
    if ([Environment]::UserInteractive -and $Host.Name -eq 'ConsoleHost') {
        Write-Host 'Press any key to close...'
        $null = $Host.UI.RawUI.ReadKey('NoEcho,IncludeKeyDown')
    }
    break
}

if ([string]::IsNullOrWhiteSpace($HtmlFile)) {
    $HtmlFile = Join-Path $PSScriptRoot 'Parts-Management-Web-v2.html'
}
$HtmlFile = (Resolve-Path -LiteralPath $HtmlFile -ErrorAction Stop).Path
if (-not (Test-Path -LiteralPath $HtmlFile -PathType Leaf)) {
    throw "HTML file not found: $HtmlFile"
}
$htmlBytes = [System.IO.File]::ReadAllBytes($HtmlFile)

# Extra allowed hosts
$extraHosts = @()
if (-not [string]::IsNullOrWhiteSpace($ExtraHosts)) {
    foreach ($h in ($ExtraHosts -split ',')) {
        $t = $h.Trim().TrimStart('*').TrimStart('.')
        if ($t) { $extraHosts += $t.ToLowerInvariant() }
    }
}

function Write-Response {
    param(
        [System.Net.Sockets.TcpClient]$Client,
        [int]$Status = 200,
        [string]$StatusText = 'OK',
        [string]$ContentType = 'application/json; charset=utf-8',
        [byte[]]$Body = $null
    )
    if ($null -eq $Body) { $Body = New-Object byte[] 0 }
    $sb = New-Object System.Text.StringBuilder
    [void]$sb.AppendLine("HTTP/1.1 $Status $StatusText")
    [void]$sb.AppendLine("Content-Type: $ContentType")
    [void]$sb.AppendLine("Content-Length: $($Body.Length)")
    [void]$sb.AppendLine('Connection: close')
    [void]$sb.AppendLine('Cache-Control: no-store')
    [void]$sb.AppendLine('Access-Control-Allow-Origin: *')
    [void]$sb.AppendLine('Access-Control-Allow-Methods: GET, POST, OPTIONS')
    [void]$sb.AppendLine('Access-Control-Allow-Headers: Content-Type')
    [void]$sb.AppendLine('Access-Control-Allow-Private-Network: true')
    [void]$sb.AppendLine()
    $headBytes = [System.Text.Encoding]::ASCII.GetBytes($sb.ToString())
    $stream = $Client.GetStream()
    $stream.Write($headBytes, 0, $headBytes.Length)
    $stream.Write($Body, 0, $Body.Length)
    $stream.Flush()
}

function Write-Json {
    param(
        [System.Net.Sockets.TcpClient]$Client,
        [object]$Obj,
        [int]$Status = 200,
        [string]$StatusText = 'OK'
    )
    $json = $Obj | ConvertTo-Json -Depth 6 -Compress
    $bytes = [System.Text.Encoding]::UTF8.GetBytes($json)
    Write-Response -Client $Client -Status $Status -StatusText $StatusText -ContentType 'application/json; charset=utf-8' -Body $bytes
}

function Test-AllowedHost {
    param([System.Uri]$Uri)
    $h = $Uri.Host.ToLowerInvariant()
    if ($h -eq 'localhost' -or $h -eq '127.0.0.1' -or $h -eq '::1') { return $true }
    if ($h -eq 'usps.gov' -or $h.EndsWith('.usps.gov')) { return $true }
    foreach ($x in $extraHosts) {
        if ($h -eq $x -or $h.EndsWith('.' + $x)) { return $true }
    }
    return $false
}

$listener = New-Object System.Net.Sockets.TcpListener([System.Net.IPAddress]::Loopback, $Port)
try {
    $listener.Start()
} catch {
    throw "Could not listen on 127.0.0.1:$Port - $($_.Exception.Message). Try another port:  -Port 9000"
}

$base = "http://127.0.0.1:$Port/"
Write-Host ''
Write-Host '  ============================================================'
Write-Host '   Parts Management System (Web) - launcher'
Write-Host "   App:       $base"
Write-Host "   HTML:      $HtmlFile"
Write-Host '   Intranet:  relayed to *.usps.gov with your Windows credentials'
Write-Host '   Stop:      close this window (or Ctrl+C)'
Write-Host '  ============================================================'
Write-Host ''
Write-Host '   Note: browser data is stored per address. If you previously'
Write-Host '         used the HTML file directly, export your data once'
Write-Host '         (Settings > Data Source > Export data file) and import'
Write-Host '         it here, then keep using this address.'
Write-Host ''
if (-not $NoBrowser) {
    try { Start-Process $base } catch { Write-Host '  (could not open the browser - open the address above manually)' }
}

$running = $true
try {
    while ($running) {
        $client = $listener.AcceptTcpClient()
        try {
            $client.ReceiveTimeout = 20000
            $stream = $client.GetStream()
            $all = New-Object System.IO.MemoryStream
            $buf = New-Object byte[] 16384
            $headerEnd = -1
            while ($headerEnd -lt 0 -and $all.Length -lt 262144) {
                $n = $stream.Read($buf, 0, $buf.Length)
                if ($n -le 0) { break }
                $all.Write($buf, 0, $n)
                $txt = [System.Text.Encoding]::ASCII.GetString($all.ToArray())
                $headerEnd = $txt.IndexOf("`r`n`r`n")
            }
            if ($headerEnd -lt 0) { $client.Close(); continue }

            $arr = $all.ToArray()
            $headText = [System.Text.Encoding]::ASCII.GetString($arr, 0, $headerEnd)
            $headLines = $headText -split "`r`n"
            $requestLine = $headLines[0]
            $rm = [regex]::Match($requestLine, '^(\S+)\s+(\S+)\s+(\S+)')
            $method = ''
            $rawPath = ''
            if ($rm.Success) { $method = $rm.Groups[1].Value; $rawPath = $rm.Groups[2].Value }
            $pathOnly = $rawPath.Split('?')[0]

            $contentLength = 0
            foreach ($l in $headLines) {
                $cm = [regex]::Match($l, '^Content-Length:\s*(\d+)')
                if ($cm.Success) { $contentLength = [int]$cm.Groups[1].Value; break }
            }
            $bodyStart = $headerEnd + 4
            $bodyMs = New-Object System.IO.MemoryStream
            if ($arr.Length -gt $bodyStart) { $bodyMs.Write($arr, $bodyStart, $arr.Length - $bodyStart) }
            while ($bodyMs.Length -lt $contentLength) {
                $n = $stream.Read($buf, 0, $buf.Length)
                if ($n -le 0) { break }
                $bodyMs.Write($buf, 0, $n)
            }
            $bodyBytes = $bodyMs.ToArray()

            if ($method -eq 'OPTIONS') {
                Write-Response -Client $client -Status 204 -StatusText 'No Content' -ContentType 'text/plain; charset=utf-8'
                $client.Close(); continue
            }

            if ($method -eq 'GET' -and $pathOnly -eq '/ping') {
                Write-Json -Client $client -Obj ([ordered]@{
                    ok = $true; app = 'pms-launcher'; version = 2
                    html = (Split-Path -Leaf $HtmlFile); port = $Port
                })
                $client.Close(); continue
            }

            if ($method -eq 'GET' -and ($pathOnly -eq '/' -or $pathOnly -eq '/index.html' -or $pathOnly -eq ('/' + (Split-Path -Leaf $HtmlFile)))) {
                Write-Response -Client $client -Status 200 -StatusText 'OK' -ContentType 'text/html; charset=utf-8' -Body $htmlBytes
                $client.Close(); continue
            }

            if ($method -eq 'POST' -and $pathOnly -eq '/fetch') {
                try {
                    $json = [System.Text.Encoding]::UTF8.GetString($bodyBytes)
                    $req = $json | ConvertFrom-Json
                    $url = [string]$req.url
                    $fm = [string]$req.method
                    if ([string]::IsNullOrWhiteSpace($url)) { throw 'Missing url.' }
                    $uri = $null
                    if (-not [System.Uri]::TryCreate($url, [System.UriKind]::Absolute, [ref]$uri)) { throw "Invalid url: $url" }
                    if ($uri.Scheme -notin @('http', 'https')) { throw "Scheme not allowed: $($uri.Scheme)" }
                    if (-not (Test-AllowedHost -Uri $uri)) { throw "Host not allowed: $($uri.Host) (only *.usps.gov and configured extra hosts)" }
                    if ($fm -and $fm.ToUpperInvariant() -notin @('GET', 'POST')) { throw "Method not allowed: $fm" }

                    $timeout = 45
                    if ($req.timeoutSec -and [int]$req.timeoutSec -gt 0) {
                        $timeout = [Math]::Min(180, [Math]::Max(5, [int]$req.timeoutSec))
                    }
                    $iwrParams = @{
                        Uri = $url
                        UseBasicParsing = $true
                        UseDefaultCredentials = $true
                        TimeoutSec = $timeout
                        MaximumRedirection = 5
                    }
                    # PowerShell 7+ refuses to send credentials over plain HTTP
                    # without this opt-in; PowerShell 5.1 has no such restriction
                    # (and no such parameter).
                    if ($PSVersionTable.PSVersion.Major -ge 6) {
                        $iwrParams.AllowUnencryptedAuthentication = $true
                    }
                    if ($fm -and $fm.ToUpperInvariant() -eq 'POST') {
                        $iwrParams.Method = 'Post'
                        if ($req.form) {
                            $iwrParams.ContentType = 'application/x-www-form-urlencoded'
                            $iwrParams.Body = $req.form
                        }
                    } else {
                        $iwrParams.Method = 'Get'
                    }
                    try {
                        $resp = Invoke-WebRequest @iwrParams
                        $result = [ordered]@{ ok = $true; status = [int]$resp.StatusCode; text = [string]$resp.Content }
                    } catch {
                        $st = 0
                        if ($_.Exception.Response) { try { $st = [int]$_.Exception.Response.StatusCode } catch { } }
                        $result = [ordered]@{ ok = $false; status = $st; error = ('Intranet request failed: ' + $_.Exception.Message) }
                    }
                    Write-Json -Client $client -Obj $result
                } catch {
                    Write-Json -Client $client -Obj ([ordered]@{ ok = $false; status = 0; error = ('Relay error: ' + $_.Exception.Message) })
                }
                $client.Close(); continue
            }

            Write-Json -Client $client -Obj ([ordered]@{ ok = $false; status = 404; error = 'Not found' }) -Status 404 -StatusText 'Not Found'
            $client.Close()
        } catch {
            try { $client.Close() } catch { }
        }
    }
} finally {
    try { $listener.Stop() } catch { }
    Write-Host ''
    Write-Host 'Launcher stopped.'
}
