<#
.SYNOPSIS
    Warm-up before running JMeter (Windows 11 / PowerShell 5.1 or later).

.DESCRIPTION
    Right after the PC is connected to the test LAN (static IP + DNS server set
    by hand), the first name resolution is slow and JMeter fails with an
    "unknown host" error. This script resolves every target host (and connects
    to its TCP port, if one is given), retrying until it succeeds, then checks
    all targets once more.

    After that, it sends each HTTP request in the request file (requests.txt)
    once with curl.exe and checks that the response status is 200. All requests
    are sent, even if some of them (or the warm-up above) failed. The hosts of
    the requests are warmed up as targets, too.

    Exit code is 0 when every check is OK, 1 otherwise.

    Name resolution uses System.Net.Dns, which goes through the Windows resolver
    (hosts file + DNS client), the same path JMeter (Java) uses.

    If running .ps1 files is restricted by the execution policy, run this
    script with warmup.bat in the same folder (it starts this script with
    "-ExecutionPolicy Bypass" for that process only).

    NOTE: This file is intentionally ASCII only. Windows PowerShell 5.1 reads a
    script without BOM as ANSI (CP932), so Japanese text could break it.

.PARAMETER Target
    Targets to warm up. Formats:
      host                 name resolution only
      host:port            name resolution + TCP connect
      http[s]://host/...   name resolution + TCP connect (port 80/443 if omitted)

.PARAMETER TargetFile
    Text file with targets (one per line, '#' starts a comment).
    Default: targets.txt next to this script, if no -Target is given.

.PARAMETER RequestFile
    Text file (UTF-8) with the HTTP requests to send after the warm-up.
    Default: requests.txt next to this script, if it exists.
    Format (see requests.sample.txt):
      [GET|POST] URL       start of a request (GET if the method is omitted)
      Name: value          request header
      (blank line)
      body                 request body (POST only, may span several lines)
    A request ends at the next request line or at a line starting with "###".
    Lines starting with '#' are comments.

.PARAMETER MaxAttempts
    Max attempts per target (default: 10).

.PARAMETER IntervalSec
    Wait between attempts in seconds (default: 3).

.PARAMETER TimeoutSec
    Timeout of a single check in seconds (default: 5).

.PARAMETER HttpTimeoutSec
    Timeout of a single HTTP request in seconds (default: 30).

.PARAMETER SkipCertificateCheck
    Do not verify the server certificate of HTTPS requests
    (e.g. for a test server with a self-signed certificate).

.PARAMETER NoFlushDns
    Do not run "ipconfig /flushdns" before a retry.

.EXAMPLE
    .\warmup.bat app.test.local db.test.local:5432

.EXAMPLE
    .\warmup.bat -TargetFile .\targets.txt -MaxAttempts 20

.EXAMPLE
    .\warmup.bat -RequestFile .\requests.txt -SkipCertificateCheck

.EXAMPLE
    powershell -NoProfile -ExecutionPolicy Bypass -File .\warmup.ps1 -TargetFile .\targets.txt
#>
[CmdletBinding()]
param(
    [Parameter(Position = 0, ValueFromRemainingArguments = $true)]
    [string[]]$Target,
    [string]$TargetFile,
    [string]$RequestFile,
    [int]$MaxAttempts = 10,
    [int]$IntervalSec = 3,
    [int]$TimeoutSec = 5,
    [int]$HttpTimeoutSec = 30,
    [switch]$SkipCertificateCheck,
    [switch]$NoFlushDns
)

$ErrorActionPreference = 'Stop'
if ($PSVersionTable.PSVersion.Major -ge 7) { $PSNativeCommandUseErrorActionPreference = $false }

function Exit-Usage([string]$Message) {
    Write-Host "ERROR: $Message" -ForegroundColor Red
    Write-Host "Try 'warmup.bat -Help' (or 'Get-Help .\warmup.ps1 -Detailed') for help."
    exit 2
}

if ($MaxAttempts -lt 1 -or $MaxAttempts -gt 1000) { Exit-Usage '-MaxAttempts must be an integer between 1 and 1000' }
if ($IntervalSec -lt 0 -or $IntervalSec -gt 3600) { Exit-Usage '-IntervalSec must be an integer between 0 and 3600' }
if ($TimeoutSec -lt 1 -or $TimeoutSec -gt 300) { Exit-Usage '-TimeoutSec must be an integer between 1 and 300' }
if ($HttpTimeoutSec -lt 1 -or $HttpTimeoutSec -gt 3600) { Exit-Usage '-HttpTimeoutSec must be an integer between 1 and 3600' }

# ---- Build the target list ---------------------------------------------------

# Split "host", "host:port", "[v6]:port" or "http(s)://host[:port]/path".
function ConvertTo-TargetInfo([string]$Raw) {
    $rest = $Raw
    $port = $null
    if ($rest -match '^https://') { $port = 443; $rest = $rest.Substring(8) }
    elseif ($rest -match '^http://') { $port = 80; $rest = $rest.Substring(7) }
    $rest = ($rest -split '[/?#]', 2)[0]                    # drop path / query / fragment
    $rest = $rest.Substring($rest.LastIndexOf('@') + 1)     # drop user:pass@

    $hostName = $null
    $portText = $null
    if ($rest -match '^\[([^\]]+)\](?::(\d+))?$') {          # [IPv6]:port
        $hostName = $Matches[1]; $portText = $Matches[2]
    }
    elseif ($rest -match '^([^:]+)(?::(\d+))?$') {           # host:port
        $hostName = $Matches[1]; $portText = $Matches[2]
    }
    elseif ($rest -match '^[0-9A-Fa-f:.]*:[0-9A-Fa-f:.]*:[0-9A-Fa-f:.]*$') { # bare IPv6
        $hostName = $rest
    }
    else {
        Exit-Usage "invalid target: $Raw"
    }
    if ($hostName.StartsWith('-')) {
        Exit-Usage "invalid target: $Raw"
    }
    if ($portText) {
        $parsedPort = 0
        if (-not [int]::TryParse($portText, [ref]$parsedPort) -or $parsedPort -lt 1 -or $parsedPort -gt 65535) {
            Exit-Usage "invalid port in target: $Raw"
        }
        $port = $parsedPort
    }
    if ($null -ne $port -and ($port -lt 1 -or $port -gt 65535)) {
        Exit-Usage "invalid port in target: $Raw"
    }

    $label = $hostName
    if ($null -ne $port) {
        if ($hostName.Contains(':')) { $label = "[$hostName]:$port" } else { $label = "${hostName}:$port" }
    }
    # LastDetail keeps the error of the last failed check (for the result).
    return New-Object PSObject -Property @{ Host = $hostName; Port = $port; Label = $label; LastDetail = '' }
}

$rawTargets = New-Object System.Collections.Generic.List[string]

# "-File warmup.ps1 -Target a,b" passes "a,b" as ONE string, so split non-URL tokens on commas.
if ($Target) {
    foreach ($item in $Target) {
        foreach ($chunk in ($item -split '\s+')) {
            if (-not $chunk) { continue }
            if ($chunk -match '^https?://') {
                foreach ($word in ($chunk -split ',(?=https?://)')) {
                    if ($word) { $rawTargets.Add($word) }
                }
            }
            else {
                foreach ($word in ($chunk -split ',')) {
                    if ($word) { $rawTargets.Add($word) }
                }
            }
        }
    }
}

if ($rawTargets.Count -eq 0 -and -not $TargetFile) {
    $defaultFile = Join-Path $PSScriptRoot 'targets.txt'
    if (Test-Path -LiteralPath $defaultFile -PathType Leaf) { $TargetFile = $defaultFile }
}

if ($TargetFile) {
    if (-not (Test-Path -LiteralPath $TargetFile -PathType Leaf)) {
        Exit-Usage "cannot read target file: $TargetFile"
    }
    # Resolve the path first: .NET methods do not follow Set-Location.
    $targetPath = (Resolve-Path -LiteralPath $TargetFile).ProviderPath
    $targetText = [System.IO.File]::ReadAllText($targetPath, (New-Object System.Text.UTF8Encoding($false, $false)))
    if ($targetText.Length -gt 0 -and $targetText[0] -eq [char]0xFEFF) { $targetText = $targetText.Substring(1) }
    foreach ($line in ($targetText -split "`r?`n")) {
        $line = $line -replace '#.*$', ''
        foreach ($word in ($line -split '\s+')) {
            if ($word) { $rawTargets.Add($word) }
        }
    }
}

# ---- Read the HTTP requests --------------------------------------------------
#
# Format (see requests.sample.txt):
#   [GET|POST] URL    start of a request (GET if the method is omitted)
#   Name: value       request header
#   (blank line)
#   body              request body (POST only, may span several lines)
# A request ends at the next request line or at a "###" line. '#' = comment.

$requests = New-Object System.Collections.Generic.List[object]

if (-not $RequestFile) {
    $defaultFile = Join-Path $PSScriptRoot 'requests.txt'
    if (Test-Path -LiteralPath $defaultFile -PathType Leaf) { $RequestFile = $defaultFile }
}

function Exit-RequestFileError([int]$LineNo, [string]$Message) {
    $where = $RequestFile
    if ($LineNo -gt 0) { $where = '{0} line {1}' -f $RequestFile, $LineNo }
    Write-Host ('ERROR: {0}: {1}' -f $where, $Message) -ForegroundColor Red
    Write-Host 'See requests.sample.txt for the format.'
    exit 2
}

# "[METHOD] http(s)://..." starts a new request. Unsupported methods (PUT, ...)
# are matched here too, so that they can be reported as errors.
$RequestLinePattern = '^\s*(?:(GET|POST|PUT|DELETE|PATCH|HEAD|OPTIONS|TRACE|CONNECT)\s+)?(https?://\S+)(?:\s+HTTP/[\d.]+)?\s*$'
$HeaderPattern = '^[A-Za-z0-9!#$%&*+.^_|~-]+:'

# Finish the request being read and add it to $requests.
function Add-Request($Current) {
    if ($null -eq $Current) { return }
    $lines = $Current.Body.ToArray()
    $first = 0
    $last = $lines.Count - 1
    # Blank lines before and after the body are ignored.
    while ($first -le $last -and $lines[$first].Trim() -eq '') { $first++ }
    while ($last -ge $first -and $lines[$last].Trim() -eq '') { $last-- }
    $body = ''
    if ($first -le $last) { $body = $lines[$first..$last] -join "`n" }
    $requests.Add((New-Object PSObject -Property @{
        Method  = $Current.Method
        Url     = $Current.Url
        Headers = $Current.Headers.ToArray()
        Body    = $body
        Label   = '{0,-4} {1}' -f $Current.Method, $Current.Url
    }))
}

function Read-RequestFile([string]$Path) {
    # The body is sent as UTF-8, so the file must be UTF-8. (Get-Content of
    # Windows PowerShell 5.1 would read a file without BOM as CP932.)
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    try {
        $text = (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes)
    }
    catch {
        Exit-RequestFileError 0 'the file is not UTF-8 text. Save it in UTF-8.'
    }
    $text = $text.TrimStart([char]0xFEFF)       # BOM

    $current = $null
    $state = 'none'
    $lines = $text -split '\r?\n'
    for ($i = 0; $i -lt $lines.Count; $i++) {
        $line = $lines[$i]
        $lineNo = $i + 1
        if ($line -match '^\s*###') {           # separator
            Add-Request $current
            $current = $null
            $state = 'none'
            continue
        }
        if ($line -match '^\s*#') { continue }  # comment
        if ($line -match $RequestLinePattern) { # start of a new request
            $method = 'GET'
            if ($Matches[1]) { $method = $Matches[1].ToUpperInvariant() }
            $url = $Matches[2]
            $schemeEnd = $url.IndexOf('://')                # "HTTPS://..." is accepted, too
            $url = $url.Substring(0, $schemeEnd).ToLowerInvariant() + $url.Substring($schemeEnd)
            if ($method -ne 'GET' -and $method -ne 'POST') {
                Exit-RequestFileError $lineNo ("unsupported method '{0}' (use GET or POST)" -f $method)
            }
            Add-Request $current
            $current = @{
                Method  = $method
                Url     = $url
                Headers = (New-Object System.Collections.Generic.List[string])
                Body    = (New-Object System.Collections.Generic.List[string])
            }
            $state = 'headers'
            continue
        }
        $trimmed = $line.Trim()
        if ($state -eq 'none') {
            if ($trimmed -eq '') { continue }
            Exit-RequestFileError $lineNo ("expected a request line like 'GET https://host/path': {0}" -f $trimmed)
        }
        elseif ($state -eq 'headers') {         # headers, up to a blank line
            if ($trimmed -eq '') {
                $state = 'body'
                continue
            }
            if ($trimmed -notmatch $HeaderPattern) {
                Exit-RequestFileError $lineNo ("invalid header (write 'Name: value'; put a blank line before the body): {0}" -f $trimmed)
            }
            $current.Headers.Add($trimmed)
        }
        else {                                  # body, after the blank line
            if ($current.Method -eq 'GET') {
                if ($trimmed -eq '') { continue }
                Exit-RequestFileError $lineNo ("a GET request cannot have a body (use POST): {0}" -f $trimmed)
            }
            $current.Body.Add($line)
        }
    }
    Add-Request $current
}

if ($RequestFile) {
    if (-not (Test-Path -LiteralPath $RequestFile -PathType Leaf)) {
        Exit-Usage "cannot read request file: $RequestFile"
    }
    # Resolve the path first: .NET methods do not follow Set-Location.
    Read-RequestFile (Resolve-Path -LiteralPath $RequestFile).ProviderPath
}

# ---- Split the targets ---------------------------------------------------------

$targets = New-Object System.Collections.Generic.List[object]
$seen = @{}
function Add-Target([string]$Raw) {
    $info = ConvertTo-TargetInfo $Raw
    if (-not $seen.ContainsKey($info.Label)) {      # ignore duplicates
        $seen[$info.Label] = $true
        $targets.Add($info)
    }
}
foreach ($raw in $rawTargets) { Add-Target $raw }
# The hosts of the HTTP requests are warmed up, too.
foreach ($request in $requests) { Add-Target $request.Url }

if ($targets.Count -eq 0) { Exit-Usage 'no targets given' }

# Call curl.exe explicitly: in Windows PowerShell, "curl" is an alias of
# Invoke-WebRequest. (curl.exe comes with Windows 10 1803 or later.)
$CurlPath = $null
if ($requests.Count -gt 0) {
    $curlCommand = Get-Command -Name 'curl.exe', 'curl' -CommandType Application -ErrorAction SilentlyContinue |
        Select-Object -First 1
    if (-not $curlCommand) { Exit-Usage "curl.exe is required for the HTTP requests in $RequestFile" }
    $CurlPath = $curlCommand.Path
}

# ---- Checks ------------------------------------------------------------------

function New-CheckResult([bool]$Ok, [string]$Detail, [string]$Excerpt = '') {
    return New-Object PSObject -Property @{ Ok = $Ok; Detail = $Detail; Excerpt = $Excerpt }
}

# Check one target: resolve the name, then connect to the port (if any).
function Test-Target($Info) {
    $timeoutMs = $TimeoutSec * 1000
    $sw = [System.Diagnostics.Stopwatch]::StartNew()

    $addresses = @()
    try {
        $task = [System.Net.Dns]::GetHostAddressesAsync($Info.Host)
        if (-not $task.Wait($timeoutMs)) {
            return New-CheckResult $false "DNS timeout (${TimeoutSec}s)"
        }
        $addresses = @($task.Result)
    }
    catch {
        $message = $_.Exception.GetBaseException().Message
        return New-CheckResult $false ("DNS: {0} ({1} ms)" -f $message, $sw.ElapsedMilliseconds)
    }
    if ($addresses.Count -eq 0) {
        return New-CheckResult $false ("DNS: no address returned ({0} ms)" -f $sw.ElapsedMilliseconds)
    }
    $detail = "DNS {0} ({1} ms)" -f (($addresses | ForEach-Object { $_.ToString() }) -join ','), $sw.ElapsedMilliseconds

    if ($null -eq $Info.Port) { return New-CheckResult $true $detail }

    # Try IPv4 addresses first, like Java does by default.
    $ordered = @($addresses | Where-Object { $_.AddressFamily -eq [System.Net.Sockets.AddressFamily]::InterNetwork }) +
               @($addresses | Where-Object { $_.AddressFamily -ne [System.Net.Sockets.AddressFamily]::InterNetwork })
    $sw.Restart()
    $lastError = 'connect failed'
    foreach ($address in $ordered) {
        $client = New-Object System.Net.Sockets.TcpClient($address.AddressFamily)
        try {
            $task = $client.ConnectAsync($address, [int]$Info.Port)
            if ($task.Wait($timeoutMs)) {
                return New-CheckResult $true ("{0}, TCP {1} connected ({2} ms)" -f $detail, $Info.Port, $sw.ElapsedMilliseconds)
            }
            $lastError = "timeout (${TimeoutSec}s)"
        }
        catch {
            $lastError = $_.Exception.GetBaseException().Message
        }
        finally {
            $client.Close()
        }
    }
    return New-CheckResult $false ("{0}, TCP {1} {2}" -f $detail, $Info.Port, $lastError)
}

# Windows caches failed lookups for a while; clear the cache so that a retry
# really asks the DNS server again. (Does not require administrator rights.)
function Clear-DnsCache {
    if ($NoFlushDns -or $env:OS -ne 'Windows_NT') { return }
    try { & ipconfig.exe /flushdns | Out-Null } catch { }
}

$Utf8NoBom = New-Object System.Text.UTF8Encoding($false)

# Reason phrases of HTTP status codes (for the messages).
$HttpReasons = @{
    201 = 'Created'; 202 = 'Accepted'; 204 = 'No Content'
    301 = 'Moved Permanently'; 302 = 'Found'; 303 = 'See Other'; 304 = 'Not Modified'
    307 = 'Temporary Redirect'; 308 = 'Permanent Redirect'
    400 = 'Bad Request'; 401 = 'Unauthorized'; 403 = 'Forbidden'; 404 = 'Not Found'
    405 = 'Method Not Allowed'; 408 = 'Request Timeout'; 409 = 'Conflict'
    413 = 'Content Too Large'; 415 = 'Unsupported Media Type'; 422 = 'Unprocessable Content'
    429 = 'Too Many Requests'; 500 = 'Internal Server Error'; 501 = 'Not Implemented'
    502 = 'Bad Gateway'; 503 = 'Service Unavailable'; 504 = 'Gateway Timeout'
}

# Quote a value for a curl config file ("curl.exe -K FILE").
function ConvertTo-CurlConfigString([string]$Value) {
    return '"' + ($Value -replace '\\', '\\' -replace '"', '\"') + '"'
}

# The ANSI code page of Windows (CP932 on Japanese Windows).
function Get-AnsiEncoding {
    try { return [System.Text.Encoding]::GetEncoding([System.Globalization.CultureInfo]::CurrentCulture.TextInfo.ANSICodePage) }
    catch { return [System.Text.Encoding]::Default }
}

# Read an error message file of curl.exe. It is UTF-8 or ANSI text, depending
# on how curl.exe was built (Windows error messages can be in Japanese).
function Read-CurlMessage([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }
    $bytes = [System.IO.File]::ReadAllBytes($Path)
    try { return (New-Object System.Text.UTF8Encoding($false, $true)).GetString($bytes) }
    catch { return (Get-AnsiEncoding).GetString($bytes) }
}

# The beginning of the response body as one line (for a failed request).
function Get-ResponseExcerpt([string]$Path) {
    if (-not (Test-Path -LiteralPath $Path -PathType Leaf)) { return '' }
    $buffer = New-Object byte[] 2000
    $stream = [System.IO.File]::OpenRead($Path)
    try { $count = $stream.Read($buffer, 0, $buffer.Length) }
    finally { $stream.Dispose() }
    $text = [System.Text.Encoding]::UTF8.GetString($buffer, 0, $count)
    $text = ($text -replace '[\x00-\x1F\x7F\uFEFF]', ' ' -replace '\s+', ' ').TrimEnd([char]0xFFFD).Trim()
    if ($text.Length -gt 120) { $text = $text.Substring(0, 120) + '...' }
    return $text
}

# Send one HTTP request with curl.exe. Ok is $true when the status is 200.
# The URL and the headers are passed in a curl config file, not as arguments,
# so that double quotes in them reach the server exactly as written (Windows
# PowerShell 5.1 drops them from the arguments of a native command). The body
# is passed in a file for the same reason.
function Invoke-HttpCheck($Request) {
    $configFile = Join-Path $WorkDir 'curl.cfg'
    $bodyFile = Join-Path $WorkDir 'body.bin'
    $responseFile = Join-Path $WorkDir 'response.bin'
    $stderrFile = Join-Path $WorkDir 'stderr.txt'
    foreach ($file in $responseFile, $stderrFile) {
        if (Test-Path -LiteralPath $file) { Remove-Item -LiteralPath $file -Force }
    }

    $config = New-Object System.Collections.Generic.List[string]
    $config.Add('silent')
    $config.Add('show-error')
    $config.Add('max-time = ' + $HttpTimeoutSec)
    $config.Add('write-out = "%{http_code}|%{time_total}|%{redirect_url}"')
    if ($SkipCertificateCheck) { $config.Add('insecure') }
    # Skip the certificate revocation check (Schannel): a test LAN usually
    # cannot reach the CRL servers. Java (JMeter) does not check it either.
    if ($env:OS -eq 'Windows_NT') { $config.Add('ssl-no-revoke') }
    $config.Add('url = ' + (ConvertTo-CurlConfigString $Request.Url))
    foreach ($header in $Request.Headers) {
        $config.Add('header = ' + (ConvertTo-CurlConfigString $header))
    }
    [System.IO.File]::WriteAllText($configFile, ($config.ToArray() -join "`n") + "`n", $Utf8NoBom)

    # File paths are passed as arguments, not in the config file, so that a
    # TEMP path with a Japanese user name works with any build of curl.exe.
    # -q must come first to ignore user curl settings (redirects, retries, etc.).
    $curlArgs = @('-q', '--globoff', '--stderr', $stderrFile, '-K', $configFile, '-o', $responseFile)
    if ($Request.Method -eq 'POST') {
        [System.IO.File]::WriteAllText($bodyFile, $Request.Body, $Utf8NoBom)
        $curlArgs += @('--data-binary', ('@' + $bodyFile))
    }
    $writeOut = & $CurlPath @curlArgs
    $exitCode = $LASTEXITCODE

    $code = '000'
    $seconds = ''
    $location = ''
    if ((@($writeOut) -join '') -match '^(\d{3})\|([^|]*)\|(.*)$') {
        $code = $Matches[1]
        $seconds = $Matches[2]
        $location = $Matches[3]
    }
    $elapsed = ''
    if ($seconds -match '^(\d+)[.,](\d{3})') {
        $elapsed = ' ({0} ms)' -f ([int]$Matches[1] * 1000 + [int]$Matches[2])
    }

    if ($exitCode -ne 0) {
        # No HTTP response: name resolution, connection, timeout, TLS error, ...
        $lines = @((Read-CurlMessage $stderrFile) -split '\r?\n' | Where-Object { $_.Trim() -ne '' })
        $errorLines = @($lines | Where-Object { $_ -match '^curl: \(' })
        if ($errorLines.Count -gt 0) { $message = $errorLines[-1].Trim() }
        elseif ($lines.Count -gt 0) { $message = ($lines -join ' ').Trim() }
        else { $message = 'curl.exe exit code {0}' -f $exitCode }
        if (($exitCode -eq 51 -or $exitCode -eq 60) -and -not $SkipCertificateCheck) {
            $message += ' (to skip the certificate check, run with -SkipCertificateCheck)'
        }
        return New-CheckResult $false $message
    }
    if ($code -eq '200') { return New-CheckResult $true ('HTTP 200' + $elapsed) }
    if ($code -eq '000') { return New-CheckResult $false 'no HTTP response' }

    $detail = 'HTTP ' + $code
    $reason = $HttpReasons[[int]$code]
    if ($reason) { $detail += ' ' + $reason }
    $detail += ', expected 200' + $elapsed
    if ($location) { $detail += ', Location: ' + $location }
    return New-CheckResult $false $detail (Get-ResponseExcerpt $responseFile)
}

Write-Host ("=== JMeter warm-up: {0} target(s), max {1} attempts, interval {2}s, timeout {3}s ===" -f `
    $targets.Count, $MaxAttempts, $IntervalSec, $TimeoutSec)
if (Get-Command Get-DnsClientServerAddress -ErrorAction SilentlyContinue) {
    try {
        Get-DnsClientServerAddress -AddressFamily IPv4 |
            Where-Object { $_.ServerAddresses } |
            ForEach-Object { Write-Host ("DNS servers: {0} [{1}]" -f ($_.ServerAddresses -join ', '), $_.InterfaceAlias) }
    }
    catch { }
}

# Retry only the targets that have not succeeded yet, until all of them are OK
# or MaxAttempts is reached.
# NOTE: do not write "@($targets)" here. Windows PowerShell 5.1 fails with
# "Argument types do not match" when @() is applied to a generic List.
$pending = $targets.ToArray()
$attempt = 1
while ($true) {
    $failed = @()
    foreach ($info in $pending) {
        $result = Test-Target $info
        if ($result.Ok) {
            Write-Host ("[ OK ] {0,-30} {1} (attempt {2})" -f $info.Label, $result.Detail, $attempt) -ForegroundColor Green
        }
        else {
            Write-Host ("[FAIL] {0,-30} {1} (attempt {2}/{3})" -f $info.Label, $result.Detail, $attempt, $MaxAttempts) -ForegroundColor Yellow
            $info.LastDetail = $result.Detail
            $failed += $info
        }
    }
    $pending = $failed
    if ($pending.Count -eq 0 -or $attempt -ge $MaxAttempts) { break }
    $attempt++
    Write-Host ("  ... {0} target(s) not ready, retrying in {1}s" -f $pending.Count, $IntervalSec)
    Start-Sleep -Seconds $IntervalSec
    Clear-DnsCache
}

# Final verification: check every target once more in the warmed-up state.
$ng = @()
if ($pending.Count -eq 0) {
    Write-Host '--- verify ---'
    foreach ($info in $targets) {
        $result = Test-Target $info
        if ($result.Ok) {
            Write-Host ("[ OK ] {0,-30} {1}" -f $info.Label, $result.Detail) -ForegroundColor Green
        }
        else {
            Write-Host ("[FAIL] {0,-30} {1}" -f $info.Label, $result.Detail) -ForegroundColor Red
            $info.LastDetail = $result.Detail
            $ng += $info
        }
    }
}
else {
    $ng = $pending
}

# HTTP check: send every request once, even if some of them (or the warm-up
# above) failed.
$httpNg = New-Object System.Collections.Generic.List[object]
if ($requests.Count -gt 0) {
    $width = 30                                 # column width (max 60)
    foreach ($request in $requests) {
        if ($request.Label.Length -gt $width) { $width = $request.Label.Length }
    }
    if ($width -gt 60) { $width = 60 }

    Write-Host ("--- HTTP check: {0} request(s), timeout {1}s ---" -f $requests.Count, $HttpTimeoutSec)
    $WorkDir = Join-Path ([System.IO.Path]::GetTempPath()) ('warmup-' + [System.IO.Path]::GetRandomFileName())
    [System.IO.Directory]::CreateDirectory($WorkDir) | Out-Null
    try {
        foreach ($request in $requests) {
            $result = Invoke-HttpCheck $request
            $line = '{0} {1}' -f $request.Label.PadRight($width), $result.Detail
            if ($result.Ok) {
                Write-Host ('[ OK ] ' + $line) -ForegroundColor Green
            }
            else {
                Write-Host ('[FAIL] ' + $line) -ForegroundColor Red
                if ($result.Excerpt) { Write-Host ('       response: ' + $result.Excerpt) }
                $httpNg.Add((New-Object PSObject -Property @{
                    Label  = '{0} {1}' -f $request.Method, $request.Url
                    Detail = $result.Detail
                }))
            }
        }
    }
    finally {
        Remove-Item -LiteralPath $WorkDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

if ($ng.Count -eq 0 -and $httpNg.Count -eq 0) {
    $summary = 'all {0} target(s) are ready' -f $targets.Count
    if ($requests.Count -gt 0) { $summary += ', all {0} HTTP request(s) returned 200' -f $requests.Count }
    Write-Host ("=== RESULT: OK - {0}. You can start JMeter. ===" -f $summary) -ForegroundColor Green
    exit 0
}

$parts = @()
if ($ng.Count -gt 0) { $parts += '{0} of {1} target(s)' -f $ng.Count, $targets.Count }
if ($httpNg.Count -gt 0) { $parts += '{0} of {1} HTTP request(s)' -f $httpNg.Count, $requests.Count }
Write-Host ("=== RESULT: NG - {0} failed: ===" -f ($parts -join ' and ')) -ForegroundColor Red
foreach ($info in $ng) { Write-Host ("  - {0}: {1}" -f $info.Label, $info.LastDetail) -ForegroundColor Red }
foreach ($item in $httpNg) { Write-Host ("  - {0}: {1}" -f $item.Label, $item.Detail) -ForegroundColor Red }
if ($ng.Count -gt 0) {
    Write-Host 'Check the LAN cable / IP address / DNS server settings, then run again.'
}
if ($httpNg.Count -gt 0) {
    Write-Host ("Check the server status and the HTTP requests in {0}, then run again." -f $RequestFile)
}
exit 1
