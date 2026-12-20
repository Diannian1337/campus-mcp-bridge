<#
.SYNOPSIS
Starts the remote read-only MCP bridge: mcp-auth-proxy wrapping the Outlook MCP stdio server,
optionally exposed over HTTPS via ngrok so personal AI agents can connect via a custom MCP connector.

.DESCRIPTION
Reads configuration from parameters, environment variables, or bridge/.env.
Requires a password file (plain-text password you create yourself) and mcp-auth-proxy on PATH or via -ProxyExe.
Note: mcp-auth-proxy accepts --password on its command line, so other local processes/users on the same host
could inspect it in the process list. Run on a trusted personal machine.

.EXAMPLE
.\bridge\start_remote_mcp.ps1 -ExternalUrl "https://your-subdomain.ngrok-free.app"

.EXAMPLE
.\bridge\start_remote_mcp.ps1 -ExternalUrl "https://mail-mcp.example.com" -NoTunnel
#>
[CmdletBinding()]
param(
    [string]$ExternalUrl = '',
    [string]$ListenAddr = '',
    [string]$ArchiveDir = '',
    [string]$PasswordFile = '',
    [string]$DataDir = '',
    [string]$ProxyExe = '',
    [string]$NgrokExe = '',
    [string]$McpExe = '',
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

$ExternalUrl  = Resolve-Setting $ExternalUrl  'MCP_EXTERNAL_URL'  ''
$ListenAddr   = Resolve-Setting $ListenAddr   'MCP_LISTEN_ADDR'   '127.0.0.1:8080'
$ArchiveDir   = Resolve-Setting $ArchiveDir   'MCP_ARCHIVE_DIR'   (Join-Path $RepoRoot 'MailArchive')
$PasswordFile = Resolve-Setting $PasswordFile 'MCP_PASSWORD_FILE' (Join-Path $RepoRoot 'password.txt')
$DataDir      = Resolve-Setting $DataDir      'MCP_DATA_DIR'      (Join-Path $RepoRoot 'data')
$ProxyExe     = Resolve-Setting $ProxyExe     'MCP_PROXY_EXE'     'mcp-auth-proxy'
$NgrokExe     = Resolve-Setting $NgrokExe     'NGROK_EXE'         'ngrok'
$McpExe       = Resolve-Setting $McpExe       'MCP_SERVER_EXE'    ''
$PythonExe    = Resolve-Setting $PythonExe    'PYTHON_EXE'        ''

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
if (-not (Test-Path -LiteralPath (Join-Path $ArchiveDir 'search.sqlite3'))) {
    Write-Warning "Archive index not found at $ArchiveDir (search.sqlite3 missing). The proxy will start, but archive_status will report unavailable until Outlook sync completes."
}

$proxyCommand = Get-Command $ProxyExe -ErrorAction SilentlyContinue
if (-not $proxyCommand) {
    throw "Could not find mcp-auth-proxy ('$ProxyExe'). Install it or set MCP_PROXY_EXE in bridge/.env."
}

# Resolve MCP stdio server command (prebuilt OutlookArchiveMCP.exe or Python mcp_server/server.py)
$mcpArgs = @()
if ($McpExe -and (Test-Path -LiteralPath $McpExe)) {
    $mcpArgs = @("`"$([IO.Path]::GetFullPath($McpExe))`"", '--archive', "`"$ArchiveNormalized`"")
} else {
    $bundledExe = Join-Path $RepoRoot 'OutlookArchiveMCP.exe'
    if (Test-Path -LiteralPath $bundledExe) {
        $mcpArgs = @("`"$bundledExe`"", '--archive', "`"$ArchiveNormalized`"")
    } else {
        if (-not $PythonExe) {
            $pyCmd = Get-Command python -ErrorAction SilentlyContinue
            if (-not $pyCmd) { $pyCmd = Get-Command py -ErrorAction SilentlyContinue }
            if (-not $pyCmd) { throw 'Python was not found on PATH and no OutlookArchiveMCP.exe was provided.' }
            $PythonExe = $pyCmd.Source
        }
        $serverScript = (Join-Path $RepoRoot 'mcp_server\server.py')
        if (-not (Test-Path -LiteralPath $serverScript)) {
            throw "MCP server script missing at $serverScript."
        }
        $mcpArgs = @("`"$PythonExe`"", "`"$serverScript`"", '--archive', "`"$ArchiveNormalized`"")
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
        throw "Could not find ngrok ('$NgrokExe'). Install ngrok, set NGROK_EXE, or pass -NoTunnel to use your own reverse proxy/tunnel."
    }
    $listenPort = ($ListenAddr -split ':')[-1]
    $ngrok = Start-Process -FilePath $ngrokCommand.Source -ArgumentList @('http', $listenPort, '--url', $ExternalUrl) `
        -WorkingDirectory $RepoRoot -WindowStyle Hidden -PassThru
    $ngrokPid = $ngrok.Id
}

$pidRecord = [ordered]@{
    started_at_utc = [DateTime]::UtcNow.ToString('o')
    external_url   = $ExternalUrl
    mcp_endpoint   = "$ExternalUrl/mcp"
    listen_addr    = $ListenAddr
    proxy_pid      = $proxy.Id
    ngrok_pid      = $ngrokPid
}
$pidFile = Join-Path $PSScriptRoot '.bridge-pids.json'
$pidRecord | ConvertTo-Json | Set-Content -LiteralPath $pidFile -Encoding UTF8

Write-Output "mcp-auth-proxy PID: $($proxy.Id)"
if ($ngrokPid) { Write-Output "ngrok PID:          $ngrokPid" }
Write-Output "MCP Connector URL:  $ExternalUrl/mcp"
Write-Output "To stop:            .\bridge\stop_remote_mcp.ps1"
