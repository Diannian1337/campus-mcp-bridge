<#
.SYNOPSIS
Stops the background mcp-auth-proxy and ngrok processes started by start_remote_mcp.ps1.
#>
[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'
$pidFile = Join-Path $PSScriptRoot '.bridge-pids.json'
if (-not (Test-Path -LiteralPath $pidFile)) {
    Write-Output 'No active bridge PID file found (bridge/.bridge-pids.json).'
    exit 0
}

$record = Get-Content -LiteralPath $pidFile -Raw -Encoding UTF8 | ConvertFrom-Json
foreach ($entry in @(
    @{ Name = 'mcp-auth-proxy'; Pid = $record.proxy_pid },
    @{ Name = 'ngrok';          Pid = $record.ngrok_pid }
)) {
    if ($entry.Pid) {
        $proc = Get-Process -Id ([int]$entry.Pid) -ErrorAction SilentlyContinue
        if ($proc) {
            Stop-Process -Id $proc.Id -Force
            Write-Output "Stopped $($entry.Name) (PID $($proc.Id))."
        } else {
            Write-Output "$($entry.Name) (PID $($entry.Pid)) is already stopped."
        }
    }
}

Remove-Item -LiteralPath $pidFile -Force -ErrorAction SilentlyContinue
Write-Output 'Remote MCP bridge stopped.'
