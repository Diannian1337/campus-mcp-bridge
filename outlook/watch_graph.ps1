#requires -Version 5.1
<# Read-only recent-mail polling. This does not replace a full-history export. #>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$SpoolRoot,
    [string]$ClientId,
    [string]$TenantId,
    [ValidateRange(15,3600)][int]$PollSeconds=30,
    [string]$StartUtc,
    [switch]$NoRememberLogin,
    [switch]$RequireSilent,
    [switch]$LibraryOnly
)
$watchLibraryOnly = $LibraryOnly
$watchRememberLogin = -not [bool]$NoRememberLogin
$watchRequireSilent = [bool]$RequireSilent
$watchPreviousManifest = $null
try {
    $previousSpoolRoot = [IO.Path]::GetFullPath($SpoolRoot)
    $previousManifestPaths = @((Join-Path $previousSpoolRoot 'resume-state.json'), (Join-Path $previousSpoolRoot 'manifest.json'))
    $historyPath = Join-Path $previousSpoolRoot 'history'
    if ([IO.Directory]::Exists($historyPath)) {
        $previousManifestPaths += @(Get-ChildItem -LiteralPath $historyPath -Filter '*manifest.json' -File | Sort-Object Name -Descending | Select-Object -ExpandProperty FullName)
    }
    foreach ($previousManifestPath in $previousManifestPaths) {
        if (-not [IO.File]::Exists($previousManifestPath)) { continue }
        try {
            $candidateManifest = [IO.File]::ReadAllText($previousManifestPath) | ConvertFrom-Json
            if ($candidateManifest.scope -eq 'new_messages_watch') { $watchPreviousManifest = $candidateManifest; break }
        } catch { }
    }
} catch { }
$watchInitialDate = [DateTime]::UtcNow.AddMinutes(-15)
if (-not $StartUtc -and $null -ne $watchPreviousManifest -and $watchPreviousManifest.scope -eq 'new_messages_watch') {
    try {
        $previousCursor = [DateTimeOffset]::Parse([string]$watchPreviousManifest.next_received_since_utc, [Globalization.CultureInfo]::InvariantCulture).UtcDateTime
        if ($previousCursor -le [DateTime]::UtcNow.AddMinutes(1)) { $watchInitialDate = $previousCursor }
    } catch { }
}
if ($StartUtc) {
    $watchInitialDate = [DateTimeOffset]::Parse($StartUtc, [Globalization.CultureInfo]::InvariantCulture).UtcDateTime
    if ($watchInitialDate -gt [DateTime]::UtcNow.AddMinutes(1)) { throw 'StartUtc must not be in the future.' }
}
$watchModuleDirectory = $PSScriptRoot
. (Join-Path $PSScriptRoot 'export_graph.ps1') -SpoolRoot $SpoolRoot -ClientId $ClientId -TenantId $TenantId -AuthMode DeviceCode -NoRememberLogin:$NoRememberLogin -RequireSilent:$RequireSilent -LibraryOnly
$script:WatchRememberLogin = $watchRememberLogin
$script:WatchRequireSilent = $watchRequireSilent
$script:WatchPreviousManifest = $watchPreviousManifest
$script:WatchAuthClientId = $ClientId
$script:WatchAuthTenantId = $TenantId
$script:ResolvedSpool = [IO.Path]::GetFullPath($SpoolRoot)
$script:WatchInitial = $watchInitialDate
$script:WatchCursor = $watchInitialDate
$script:WatchPoll = 0
$script:WatchLastSuccess = $null
$script:WatchFolderMap = @{}
$script:WatchPending = @{}
$script:WatchSelect = 'id,changeKey,parentFolderId,internetMessageId,conversationId,conversationIndex,subject,body,bodyPreview,from,sender,toRecipients,ccRecipients,bccRecipients,replyTo,receivedDateTime,sentDateTime,createdDateTime,lastModifiedDateTime,hasAttachments,isRead,isDraft,importance,categories,webLink,internetMessageHeaders'
$script:WatchInventoryErrors = @()

function Get-WatchConnectParameters {
    # Only the standalone entry point authenticates. The current-session helper
    # leaves the existing credential and its encrypted-cache preference intact.
    return (Get-ConnectParameters 'DeviceCode' $script:WatchAuthClientId $script:WatchAuthTenantId $script:WatchRememberLogin $script:WatchRequireSilent)
}

function Restore-WatchPending {
    param($Account)
    $previousAccounts = @(Get-Field $script:WatchPreviousManifest 'accounts' @())
    $sameAccount = @($previousAccounts | Where-Object { [string](Get-Field $_ 'id' '') -eq [string]$Account.id }).Count -gt 0
    if ($sameAccount) {
        foreach ($id in @(Get-Field $script:WatchPreviousManifest 'pending_retry_ids' @())) {
            if ($id -is [string] -and $id) { $script:WatchPending[$id] = $true }
        }
    }
    $messagesRoot = Join-Path $script:ResolvedSpool 'messages'
    if (-not [IO.Directory]::Exists($messagesRoot)) { return }
    foreach ($recordDirectory in @(Get-ChildItem -LiteralPath $messagesRoot -Directory -ErrorAction SilentlyContinue)) {
        if ($recordDirectory.Name -notmatch '^[a-f0-9]{64}$' -or ($recordDirectory.Attributes -band [IO.FileAttributes]::ReparsePoint)) { continue }
        $recordPath = Join-Path $recordDirectory.FullName 'record.json'
        if (-not [IO.File]::Exists($recordPath)) { continue }
        try {
            if ((Get-Item -LiteralPath $recordPath).Length -gt 33554432) { throw 'Saved record exceeds supported metadata size.' }
            $record = [IO.File]::ReadAllText($recordPath, $script:Utf8) | ConvertFrom-Json
            if ([string](Get-Field (Get-Field $record 'account') 'id' '') -ne [string]$Account.id) { continue }
            if (Get-Field $record 'complete' $false) { continue }
            $id = [string](Get-Field (Get-Field $record 'message') 'id' '')
            if ($id) { $script:WatchPending[$id] = $true }
        } catch { Add-ExportError 'pending_restore' ('Unable to inspect a saved retry record: ' + $recordDirectory.Name) }
    }
}

function Get-WatchFolder {
    param($Account, [string]$FolderId)
    if ($script:WatchFolderMap.ContainsKey($FolderId)) { return $script:WatchFolderMap[$FolderId] }
    $displayName='(Unlisted folder)'
    try {
        $metadata=Invoke-GraphGet ($script:GraphBase + '/me/mailFolders/' + [Uri]::EscapeDataString($FolderId) + '?$select=id,displayName,parentFolderId')
        $displayName=[string](Get-Field $metadata 'displayName' $displayName)
    } catch {
        if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
        Add-ExportError 'folder_metadata' ('Folder name unavailable: ' + $_.Exception.Message) $FolderId
    }
    $folder=[ordered]@{id=$FolderId; displayName=$displayName; path=$displayName; parentFolderId=$null;
        account_id=$Account.id; account=$Account; enumerated=0; exported=0; failed=0; status='recent_messages_only'}
    $script:WatchFolderMap[$FolderId]=$folder
    $script:Folders.Add($folder)
    return $folder
}

function Export-WatchMessage {
    param($Account, $Message)
    $id=[string](Get-Field $Message 'id' '')
    if (-not $id) { throw 'Graph returned a watched message without an id.' }
    $folder=Get-WatchFolder $Account ([string](Get-Field $Message 'parentFolderId' 'unknown'))
    $script:Counts.enumerated++
    $folder.enumerated++
    try {
        Export-OneMessage $Account $folder $Message
        $folder.exported++
        $key=Get-Hash ($Account.id + [char]0 + $id)
        $recordPath=Join-Path (Join-Path (Join-Path $script:ResolvedSpool 'messages') $key) 'record.json'
        $record=[IO.File]::ReadAllText($recordPath,$script:Utf8) | ConvertFrom-Json
        if (Get-Field $record 'complete' $false) { $script:WatchPending.Remove($id) }
        else { $script:WatchPending[$id]=$true }
    } catch {
        if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
        $script:Counts.failed++
        $folder.failed++
        $script:WatchPending[$id]=$true
        Add-ExportError 'watch_message' ('Unable to export watched message: ' + $_.Exception.Message) $folder.id $id
        if (Test-TransientNetworkError $_) { throw }
    }
}

function Write-WatchManifest {
    param([string]$Status)
    $manifest=[ordered]@{
        schema_version=1; source='Microsoft Graph'; status=$Status; mode='watch'; scope='new_messages_watch';
        started_at=$script:Started; finished_at=[DateTime]::UtcNow.ToString('o');
        initial_received_since_utc=$script:WatchInitial.ToString('o');
        last_successful_poll_utc=$script:WatchLastSuccess;
        next_received_since_utc=$script:WatchCursor.ToString('o'); poll_seconds=$PollSeconds;
        poll_number=$script:WatchPoll; pending_retry_count=$script:WatchPending.Count; pending_retry_ids=@($script:WatchPending.Keys);
        accounts=@($script:Accounts.ToArray()); folders=@($script:Folders.ToArray());
        errors=@($script:Errors.ToArray()); counts=$script:Counts; record_keys=@($script:RecordKeys);
        limitations=@(
            'Recent/new-message polling only. Complete means the latest recent-mail query finished within this scope; it does not mean full mailbox history was exported.'
            'The first query starts at initial_received_since_utc (default: process start minus 15 minutes). Later queries overlap the previous successful query start by five minutes.'
            'Polling uses receivedDateTime, not a mailbox delta subscription. Edits, moves, deletions, old imported messages and deliveries indexed more than five minutes late may not be detected.'
            'Folder inventory is read at startup. New unknown folders are resolved by id; their complete parent hierarchy may be unavailable.'
            'Only the signed-in primary mailbox exposed by Microsoft Graph is watched. Shared mailboxes, online archives and recoverable deleted items are outside scope.'
            'Cloud-reference attachment metadata is retained; linked cloud files are not downloaded. Failed message payloads are retried on subsequent polls.'
            'All API calls are read only. Existing exported records are retained. A separate full export is required for older mail.'
        )
    }
    if ($script:Accounts.Count -gt 0) {
        # Durable retry/cursor state survives launcher manifest rotation and
        # authentication/network failures before the next account is verified.
        $resumeState = [ordered]@{ schema_version=1; scope='new_messages_watch'; accounts=@($script:Accounts.ToArray());
            next_received_since_utc=$script:WatchCursor.ToString('o'); pending_retry_ids=@($script:WatchPending.Keys);
            saved_at_utc=[DateTime]::UtcNow.ToString('o') }
        Write-JsonAtomic (Join-Path $script:ResolvedSpool 'resume-state.json') $resumeState
    }
    Write-JsonAtomic (Join-Path $script:ResolvedSpool 'manifest.json') $manifest
}

function Invoke-WatchPoll {
    param($Account)
    Test-Cancellation
    $script:WatchPoll++
    $script:Errors=New-Object 'System.Collections.Generic.List[object]'
    foreach ($inventoryError in $script:WatchInventoryErrors) { $script:Errors.Add($inventoryError) }
    $pollStarted=[DateTime]::UtcNow
    $beforeExported=$script:Counts.exported
    $beforeReused=$script:Counts.reused
    $beforeEnumerated=$script:Counts.enumerated
    $seen=New-Object 'System.Collections.Generic.HashSet[string]'
    $filter='receivedDateTime ge ' + $script:WatchCursor.ToString('yyyy-MM-ddTHH:mm:ssZ')
    $uri=$script:GraphBase + '/me/messages?$top=50&$filter=' + [Uri]::EscapeDataString($filter) + '&$select=' + $script:WatchSelect
    $queryComplete=$false
    try {
        foreach ($message in Get-GraphCollection $uri) {
            Test-Cancellation
            $id=[string](Get-Field $message 'id' '')
            if ($id -and $seen.Add($id)) { Export-WatchMessage $Account $message }
        }
        $queryComplete=$true
    } catch {
        if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
        Add-ExportError 'watch_query' ('Recent-mail query failed; cursor was retained: ' + $_.Exception.Message)
    }
    # Retry incomplete payloads even after their received timestamp leaves the overlap.
    foreach ($id in @($script:WatchPending.Keys)) {
        if ($seen.Contains($id)) { continue }
        Test-Cancellation
        try {
            $message=Invoke-GraphGet ($script:GraphBase + '/me/messages/' + [Uri]::EscapeDataString($id) + '?$select=' + $script:WatchSelect)
            Export-WatchMessage $Account $message
        } catch {
            if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
            Add-ExportError 'watch_retry' ('A previously incomplete message is still unavailable: ' + $_.Exception.Message) '' $id
            if (Test-TransientNetworkError $_) { break }
        }
    }
    if ($queryComplete) {
        $script:WatchLastSuccess=$pollStarted.ToString('o')
        $candidate=$pollStarted.AddMinutes(-5)
        if ($candidate -gt $script:WatchInitial) { $script:WatchCursor=$candidate }
    }
    $status='partial'
    if ($queryComplete -and $script:Errors.Count -eq 0 -and $script:WatchPending.Count -eq 0) { $status='complete' }
    Write-WatchManifest $status
    $summary=[ordered]@{poll=$script:WatchPoll; status=$status; spool=$script:ResolvedSpool;
        enumerated=($script:Counts.enumerated-$beforeEnumerated); exported=($script:Counts.exported-$beforeExported);
        reused=($script:Counts.reused-$beforeReused); total_records=$script:RecordKeys.Count;
        pending_retry=$script:WatchPending.Count; errors=$script:Errors.Count;
        query_complete=$queryComplete; received_since_utc=$script:WatchCursor.ToString('o');
        last_successful_poll_utc=$script:WatchLastSuccess}
    Write-Event 'sync' ('Recent-mail poll {0}: {1}; new/updated {2}, reused {3}.' -f $script:WatchPoll,$status,$summary.exported,$summary.reused) $summary
    return $summary
}

function Start-WatchUsingCurrentGraphSession {
    <#
    Uses the caller's already authenticated Microsoft Graph SDK session.
    Never connects, disconnects, or exits the caller's PowerShell process.
    Returns {status, exit_code, spool}; cancellation/failure use exit_code=2.
    #>
    param([Parameter(Mandatory=$true)]$Account)
    $script:Errors=New-Object 'System.Collections.Generic.List[object]'
    $script:Folders=New-Object 'System.Collections.Generic.List[object]'
    $script:Accounts=New-Object 'System.Collections.Generic.List[object]'
    $script:RecordKeys=New-Object 'System.Collections.Generic.HashSet[string]'
    $script:Counts=@{enumerated=0; exported=0; reused=0; failed=0; attachment_failures=0; reference_attachments=0}
    $script:WatchFolderMap=@{}
    $script:WatchPending=@{}
    $script:WatchInventoryErrors=@()
    $script:Cancelled=$false
    $script:WatchPoll=0
    $script:WatchLastSuccess=$null
    $script:WatchCursor=$script:WatchInitial
    $script:Started=[DateTime]::UtcNow.ToString('o')
    $status='partial'
    $watchExitCode=2
    try {
        [IO.Directory]::CreateDirectory($script:ResolvedSpool) | Out-Null
        [IO.Directory]::CreateDirectory((Join-Path $script:ResolvedSpool 'messages')) | Out-Null
        if (-not (Get-Field $Account 'id' '')) { throw 'An authenticated account with an id is required to start the watcher.' }
        $script:Accounts.Add($Account)
        Restore-WatchPending $Account
        Write-WatchManifest 'in_progress'
        Test-Cancellation
        Write-Event 'account' ('Watching recent mail using the current Microsoft session: ' + [string](Get-Field $Account 'email' ''))
        Get-MailFolders $Account
        foreach ($folder in $script:Folders) { $script:WatchFolderMap[[string]$folder.id]=$folder }
        $script:WatchInventoryErrors=@($script:Errors.ToArray())
        while ($true) {
            Invoke-WatchPoll $Account | Out-Null
            for ($second=0; $second -lt $PollSeconds; $second++) { Start-Sleep -Seconds 1; Test-Cancellation }
        }
    } catch {
        if ($script:Cancelled) {
            $status='cancelled'
            Write-Event 'watch_stopped' 'Recent-mail watch stopped. Already downloaded records were retained.' @{exit_code=2; spool=$script:ResolvedSpool}
        } elseif (Test-GraphSilentAuthenticationRequired $_) {
            $status='authentication_required'; $watchExitCode=3
            Add-ExportError 'authentication_required' $_.Exception.Message
            Write-Event 'watch_stopped' 'Microsoft account verification is required. Background sign-in will not issue a device code.' @{exit_code=3; spool=$script:ResolvedSpool}
        } elseif (Test-TransientNetworkError $_) {
            $status='temporary_network_failure'; $watchExitCode=75
            Add-ExportError 'temporary_network_failure' $_.Exception.Message
            Write-Event 'watch_stopped' 'Microsoft is temporarily unreachable. The supervisor may retry with backoff; no new sign-in is required by this error.' @{exit_code=75; spool=$script:ResolvedSpool}
        } else {
            Add-ExportError 'watch_fatal' $_.Exception.Message
            Write-Event 'watch_stopped' ('Recent-mail watch stopped with an error: ' + $_.Exception.Message) @{exit_code=2; spool=$script:ResolvedSpool}
        }
        try { Write-WatchManifest $status }
        catch { Write-Event 'warning' ('Unable to save the final watch manifest: ' + $_.Exception.Message) }
    }
    return [pscustomobject]@{status=$status; exit_code=$watchExitCode; spool=$script:ResolvedSpool}
}

if ($watchLibraryOnly) { return }
[IO.Directory]::CreateDirectory($script:ResolvedSpool) | Out-Null
[IO.Directory]::CreateDirectory((Join-Path $script:ResolvedSpool 'messages')) | Out-Null
# Establish the recent-only scope before a potentially long authentication wait.
# A force-stop during sign-in must not look like a historical export snapshot.
Write-WatchManifest 'in_progress'
$connected=$false
$exitCode=3
try {
    Test-Cancellation
    $moduleRoot=Join-Path $watchModuleDirectory 'modules'
    $manifests=@(Get-ChildItem -LiteralPath $moduleRoot -Filter 'Microsoft.Graph.Authentication.psd1' -Recurse -File -ErrorAction SilentlyContinue | Sort-Object FullName -Descending)
    if ($manifests.Count -gt 0) { Import-Module $manifests[0].FullName -ErrorAction Stop }
    else { Import-Module Microsoft.Graph.Authentication -ErrorAction Stop }
    if ($script:WatchRequireSilent) { Write-Event 'authentication' 'Using saved Microsoft sign-in only. This background worker will not issue a device code.' }
    else { Write-Event 'authentication' 'Connecting to Microsoft. A device code appears only if account verification is needed. Read-only mail access.' }
    Connect-GraphAccount (Get-WatchConnectParameters)
    $connected=$true
    $user=Invoke-GraphGet ($script:GraphBase + '/me?$select=id,displayName,mail,userPrincipalName')
    $email=[string](Get-Field $user 'mail' '')
    if (-not $email) { $email=[string](Get-Field $user 'userPrincipalName' '') }
    $account=[ordered]@{id=[string](Get-Field $user 'id' ''); email=$email; displayName=[string](Get-Field $user 'displayName' ''); source='Microsoft Graph'}
    if (-not $account.id) { throw 'Microsoft Graph returned no account identifier.' }
    $watchOutcome=Start-WatchUsingCurrentGraphSession -Account $account
    $exitCode=[int]$watchOutcome.exit_code
} catch {
    if ($script:Cancelled) {
        Write-WatchManifest 'cancelled'
        Write-Event 'finished' 'Recent-mail watch stopped. Already downloaded records were retained.' @{exit_code=2}
        $exitCode=2
    } elseif (Test-GraphSilentAuthenticationRequired $_) {
        Add-ExportError 'authentication_required' $_.Exception.Message
        Write-WatchManifest 'authentication_required'
        Write-Event 'finished' 'Microsoft account verification is required; no device code was issued.' @{exit_code=3; spool=$script:ResolvedSpool}
        $exitCode=3
    } elseif (Test-TransientNetworkError $_) {
        Add-ExportError 'temporary_network_failure' $_.Exception.Message
        Write-WatchManifest 'temporary_network_failure'
        Write-Event 'finished' 'Microsoft is temporarily unreachable; retry with backoff.' @{exit_code=75; spool=$script:ResolvedSpool}
        $exitCode=75
    } else {
        Add-ExportError 'fatal' $_.Exception.Message
        if ($exitCode -eq 3) { Write-WatchManifest 'authentication_or_setup_required' }
        else { Write-WatchManifest 'partial' }
        Write-Event 'finished' ('Recent-mail watch stopped with an error: ' + $_.Exception.Message) @{exit_code=$exitCode}
    }
} finally {
    if ($connected) { try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch {} }
}
exit $exitCode
