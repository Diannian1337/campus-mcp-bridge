<#
.SYNOPSIS
Starts the remote read-only MCP bridge (mcp-auth-proxy + optional ngrok tunnel)
exposing Outlook Mail, Canvas Calendar, or both (unified mode) over HTTPS /mcp
for Claude and ChatGPT Custom MCP Connectors.

.DESCRIPTION
Reads configuration from parameters, environment variables, or bridge/.env.
Requires a password file (plain-text password you create yourself) and mcp-auth-proxy
(which provides OAuth 2.1 + PKCE and Streamable HTTP required by Claude and ChatGPT).

Note: mcp-auth-proxy takes --password on its command line, so other local processes/users
on the same host could inspect it in the process list. Run on a trusted personal machine.

.EXAMPLE
.\bridge\start_remote_mcp.ps1 -Mode unified -ExternalUrl "https://your-subdomain.ngrok-free.app"

.EXAMPLE
.\bridge\start_remote_mcp.ps1 -Mode canvas -ExternalUrl "https://campus-mcp.example.com" -NoTunnel
#>
[CmdletBinding()]
param(
    [ValidateSet('unified', 'outlook', 'canvas')][string]$Mode = '',
    [string]$ExternalUrl = '',
    [string]$ListenAddr = '',
    [string]$ArchiveDir = '',
    [string]$CanvasConfig = '',
    [string]$PasswordFile = '',
    [string]$DataDir = '',
    [string]$ProxyExe = '',
    [string]$NgrokExe = '',
    [string]$McpExe = '',
    [string]$CanvasExe = '',
    [string]$PythonExe = '',
    [switch]$NoTunnel
)

$ErrorActionPreference = 'Stop'
$RepoRoot = (Resolve-Path (Join-Path $PSScriptRoot '..')).Path

# Load optional bridge/.env key=value pairs without overriding already-set environment variables
$EnvFile = Join-Path $PSScriptRoot '.env'
if (Test-Path -LiteralPath $EnvFile) {
    foreach ($line in Get-Content -LiteralPath $EnvFile -Encoding UTF8) {
        $trimmed = $line.Trim()
        if (-not $trimmed -or $trimmed.StartsWith('#')) { continue }
        $pair = $trimmed -split '=', 2
        if ($pair.Count -eq 2) {
            $key = $pair[0].Trim()
            $val = $pair[1].Trim().Trim('"').Trim("'")
            if ($key -and -not [Environment]::GetEnvironmentVariable($key)) {
                [Environment]::SetEnvironmentVariable($key, $val, 'Process')
            }
        }
    }
}

function Resolve-Setting([string]$ParamValue, [string]$EnvName, [string]$DefaultValue) {
    if ($ParamValue) { return $ParamValue }
    $envVal = [Environment]::GetEnvironmentVariable($EnvName)
    if ($envVal) { return $envVal }
    return $DefaultValue
}

$Mode         = Resolve-Setting $Mode         'MCP_BRIDGE_MODE'   'unified'
$ExternalUrl  = Resolve-Setting $ExternalUrl  'MCP_EXTERNAL_URL'  ''
$ListenAddr   = Resolve-Setting $ListenAddr   'MCP_LISTEN_ADDR'   '127.0.0.1:8080'
$ArchiveDir   = Resolve-Setting $ArchiveDir   'MCP_ARCHIVE_DIR'   (Join-Path $RepoRoot 'MailArchive')
$CanvasConfig = Resolve-Setting $CanvasConfig 'CANVAS_CONFIG'     (Join-Path $RepoRoot 'canvas_calendar\config.json')
$PasswordFile = Resolve-Setting $PasswordFile 'MCP_PASSWORD_FILE' (Join-Path $RepoRoot 'password.txt')
$DataDir      = Resolve-Setting $DataDir      'MCP_DATA_DIR'      (Join-Path $RepoRoot 'data')
$ProxyExe     = Resolve-Setting $ProxyExe     'MCP_PROXY_EXE'     'mcp-auth-proxy'
$NgrokExe     = Resolve-Setting $NgrokExe     'NGROK_EXE'         'ngrok'
$McpExe       = Resolve-Setting $McpExe       'MCP_SERVER_EXE'    ''
$CanvasExe    = Resolve-Setting $CanvasExe    'CANVAS_MCP_EXE'    ''
$PythonExe    = Resolve-Setting $PythonExe    'PYTHON_EXE'        ''

if ($Mode -notin @('unified', 'outlook', 'canvas')) {
    throw "Invalid mode '$Mode'. Expected unified, outlook, or canvas."
}

if (-not $ExternalUrl) {
    throw 'ExternalUrl is required. Pass -ExternalUrl "https://..." or set MCP_EXTERNAL_URL in bridge/.env.'
}
$ExternalUrl = $ExternalUrl.TrimEnd('/')

if (-not (Test-Path -LiteralPath $PasswordFile)) {
    throw "Missing password file at $PasswordFile. Create it with a strong password first."
}
$password = (Get-Content -LiteralPath $PasswordFile -Raw -Encoding UTF8)
if ($password) { $password = $password.Trim() }
if (-not $password) {
    throw "$PasswordFile is empty."
}

$ArchiveNormalized = ([IO.Path]::GetFullPath($ArchiveDir)) -replace '\\', '/'
if ($Mode -in @('unified', 'outlook') -and -not (Test-Path -LiteralPath (Join-Path $ArchiveDir 'search.sqlite3'))) {
    Write-Warning "Outlook archive index not found at $ArchiveDir (search.sqlite3 missing). Outlook tools will report unavailable until sync completes."
}
if ($Mode -in @('unified', 'canvas') -and -not (Test-Path -LiteralPath $CanvasConfig) -and -not [Environment]::GetEnvironmentVariable('CANVAS_ICS_URL')) {
    Write-Warning "Canvas config not found at $CanvasConfig and CANVAS_ICS_URL is unset. Copy canvas_calendar/config.example.json to config.json to enable Canvas tools."
}

$proxyCommand = Get-Command $ProxyExe -ErrorAction SilentlyContinue
if (-not $proxyCommand) {
    throw "Could not find mcp-auth-proxy ('$ProxyExe'). Install it or set MCP_PROXY_EXE in bridge/.env."
}

function Resolve-Python {
    if ($PythonExe) { return $PythonExe }
    $pyCmd = Get-Command python -ErrorAction SilentlyContinue
    if (-not $pyCmd) { $pyCmd = Get-Command py -ErrorAction SilentlyContinue }
    if (-not $pyCmd) { throw 'Python was not found on PATH. Install Python 3.11+ or set PYTHON_EXE in bridge/.env.' }
    return $pyCmd.Source
}

$mcpArgs = @()
if ($Mode -eq 'outlook') {
    $bundledExe = if ($McpExe) { $McpExe } else { Join-Path $RepoRoot 'OutlookArchiveMCP.exe' }
    if ($bundledExe -and (Test-Path -LiteralPath $bundledExe)) {
        $mcpArgs = @("`"$([IO.Path]::GetFullPath($bundledExe))`"", '--archive', "`"$ArchiveNormalized`"")
    } else {
        $py = Resolve-Python
        $script = Join-Path $RepoRoot 'mcp_server\unified_server.py'
        $mcpArgs = @("`"$py`"", "`"$script`"", '--mode', 'outlook', '--archive', "`"$ArchiveNormalized`"")
    }
} elseif ($Mode -eq 'canvas') {
    $bundledCanvas = if ($CanvasExe) { $CanvasExe } else { Join-Path $RepoRoot 'canvas_calendar\runtime\CanvasCalendarMCP.exe' }
    if ($bundledCanvas -and (Test-Path -LiteralPath $bundledCanvas)) {
        $mcpArgs = @("`"$([IO.Path]::GetFullPath($bundledCanvas))`"")
        if (Test-Path -LiteralPath $CanvasConfig) {
            $mcpArgs += @('--config', "`"$([IO.Path]::GetFullPath($CanvasConfig))`"")
        }
    } else {
        $py = Resolve-Python
        $script = Join-Path $RepoRoot 'mcp_server\unified_server.py'
        $mcpArgs = @("`"$py`"", "`"$script`"", '--mode', 'canvas')
        if (Test-Path -LiteralPath $CanvasConfig) {
            $mcpArgs += @('--canvas-config', "`"$([IO.Path]::GetFullPath($CanvasConfig))`"")
        }
    }
} else {
    # unified mode: serves BOTH Outlook Mail Archive and Canvas Calendar + ChatGPT/Claude search & fetch
    $py = Resolve-Python
    $script = Join-Path $RepoRoot 'mcp_server\unified_server.py'
    if (-not (Test-Path -LiteralPath $script)) {
        throw "Unified MCP server script missing at $script."
    }
    $mcpArgs = @("`"$py`"", "`"$script`"", '--mode', 'unified', '--archive', "`"$ArchiveNormalized`"")
    if (Test-Path -LiteralPath $CanvasConfig) {
        $mcpArgs += @('--canvas-config', "`"$([IO.Path]::GetFullPath($CanvasConfig))`"")
    }
}

New-Item -ItemType Directory -Force $DataDir | Out-Null

$proxyArgs = @(
    '--external-url', $ExternalUrl,
    '--no-auto-tls',
    '--listen', $ListenAddr,
    '--password', "`"$password`"",
    '--data-path', "`"$([IO.Path]::GetFullPath($DataDir))`"",
    '--'
) + $mcpArgs

$proxy = Start-Process -FilePath $proxyCommand.Source -ArgumentList $proxyArgs `
    -WorkingDirectory $RepoRoot -WindowStyle Hidden -PassThru

$ngrokPid = $null
if (-not $NoTunnel) {
    $ngrokCommand = Get-Command $NgrokExe -ErrorAction SilentlyContinue
    if (-not $ngrokCommand) {
        Stop-Process -Id $proxy.Id -Force -ErrorAction SilentlyContinue
        throw "Could not find ngrok ('$NgrokExe'). Install ngrok, set NGROK_EXE, or pass -NoTunnel to use Cloudflare Tunnel / Tailscale Funnel."
    }
    $listenPort = ($ListenAddr -split ':')[-1]
    $ngrok = Start-Process -FilePath $ngrokCommand.Source -ArgumentList @('http', $listenPort, '--url', $ExternalUrl) `
        -WorkingDirectory $RepoRoot -WindowStyle Hidden -PassThru
    $ngrokPid = $ngrok.Id
}

$pidRecord = [ordered]@{
    started_at_utc = [DateTime]::UtcNow.ToString('o')
    mode           = $Mode
    external_url   = $ExternalUrl
    mcp_endpoint   = "$ExternalUrl/mcp"
    listen_addr    = $ListenAddr
    proxy_pid      = $proxy.Id
    ngrok_pid      = $ngrokPid
}
$pidFile = Join-Path $PSScriptRoot '.bridge-pids.json'
$pidRecord | ConvertTo-Json | Set-Content -LiteralPath $pidFile -Encoding UTF8

Write-Output "Bridge Mode:        $Mode"
Write-Output "mcp-auth-proxy PID: $($proxy.Id)"
if ($ngrokPid) { Write-Output "ngrok PID:          $ngrokPid" }
Write-Output "MCP Connector URL:  $ExternalUrl/mcp"
Write-Output "Compatible with:    Claude Custom Connectors & ChatGPT Custom MCP Connectors"
Write-Output "To stop:            .\bridge\stop_remote_mcp.ps1"
