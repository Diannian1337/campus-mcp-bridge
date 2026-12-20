#requires -Version 7.0
<# Set up or verify remembered read-only Microsoft login without exporting mail. #>
[CmdletBinding()]
param(
    [string]$ClientId,
    [string]$TenantId,
    [switch]$NoRememberLogin,
    [switch]$RequireSilent
)
$ErrorActionPreference = 'Stop'
if ($RequireSilent -and $NoRememberLogin) { throw 'RequireSilent cannot be combined with NoRememberLogin.' }
$setupDirectory = Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'OutlookMailArchive/auth/setup'
$setupClient = $ClientId
$setupTenant = $TenantId
$setupRemember = -not [bool]$NoRememberLogin
$setupSilent = [bool]$RequireSilent
. (Join-Path $PSScriptRoot 'export_graph.ps1') -SpoolRoot $setupDirectory -LibraryOnly
$script:ResolvedSpool = $setupDirectory
[IO.Directory]::CreateDirectory($setupDirectory) | Out-Null
$connected = $false
$exitCode = 3
try {
    $moduleRoot = Join-Path $PSScriptRoot 'modules'
    $manifests = @(Get-ChildItem -LiteralPath $moduleRoot -Filter 'Microsoft.Graph.Authentication.psd1' -Recurse -File -ErrorAction SilentlyContinue | Sort-Object FullName -Descending)
    if ($manifests.Count -gt 0) { Import-Module $manifests[0].FullName -ErrorAction Stop }
    else { Import-Module Microsoft.Graph.Authentication -ErrorAction Stop }
    $parameters = Get-ConnectParameters 'DeviceCode' $setupClient $setupTenant $setupRemember
    $parameters.RequireSilent = $setupSilent
    Connect-GraphAccount $parameters
    $connected = $true
    $user = Invoke-GraphGet ($script:GraphBase + '/me?$select=id,displayName,mail,userPrincipalName')
    $email = [string](Get-Field $user 'mail' '')
    if (-not $email) { $email = [string](Get-Field $user 'userPrincipalName' '') }
    Write-Event 'auth_setup_complete' 'Microsoft account verified. No mail export or archive index was changed.' @{
        account_id = [string](Get-Field $user 'id' '')
        email = $email
        display_name = [string](Get-Field $user 'displayName' '')
        remember_login = $setupRemember
        silent_verification = $setupSilent
        account_record_saved = [bool]$script:LongWaitGraphRecordLoaded
        cache_name = $(if ($setupRemember) { 'OutlookLocalArchive.Graph.v1' } else { $null })
    }
    $exitCode = 0
} catch {
    $failureStatus = 'authentication_or_setup_required'
    if (Test-GraphSilentAuthenticationRequired $_) { $failureStatus = 'authentication_required'; $exitCode = 3 }
    elseif (Test-TransientNetworkError $_) { $failureStatus = 'temporary_network_failure'; $exitCode = 75 }
    Write-Event 'auth_setup_failed' (Protect-DiagnosticText $_.Exception.Message 2000) @{ silent_verification = $setupSilent; status = $failureStatus; exit_code = $exitCode }
} finally {
    if ($connected) { try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { } }
}
exit $exitCode
