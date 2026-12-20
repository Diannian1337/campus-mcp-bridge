param([string]$ModulePath = '')
$ErrorActionPreference = 'Stop'
if ($ModulePath -and (Test-Path -LiteralPath $ModulePath)) {
    Import-Module $ModulePath -ErrorAction Stop
} else {
    Import-Module Microsoft.Graph.Authentication -ErrorAction Stop
}
$PSVersionTable.PSVersion.ToString()
