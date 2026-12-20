#requires -Version 5.1
<#
Read-only Microsoft Graph export. Authentication belongs to Microsoft's SDK.
The spool is local sensitive mail data. No access tokens or passwords are written.
Exit codes: 0 complete within documented scope, 2 partial/cancelled, 3 setup/auth failure.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory = $true)][string]$SpoolRoot,
    [string]$ClientId,
    [string]$TenantId,
    [ValidateSet('Wam', 'DeviceCode')][string]$AuthMode = 'DeviceCode',
    [switch]$NoRememberLogin,
    [switch]$RequireSilent,
    [switch]$WatchAfterExport,
    [switch]$LibraryOnly
)

$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$script:GraphBase = 'https://graph.microsoft.com/v1.0'
$script:GraphHeaders = @{ Prefer = 'IdType="ImmutableId"' }
$script:Utf8 = New-Object System.Text.UTF8Encoding($false)
$script:Errors = New-Object 'System.Collections.Generic.List[object]'
$script:Folders = New-Object 'System.Collections.Generic.List[object]'
$script:Accounts = New-Object 'System.Collections.Generic.List[object]'
$script:RecordKeys = New-Object 'System.Collections.Generic.HashSet[string]'
$script:Counts = @{ enumerated = 0; exported = 0; reused = 0; failed = 0; attachment_failures = 0; reference_attachments = 0 }
$script:Cancelled = $false
$script:Started = [DateTime]::UtcNow.ToString('o')

function Get-Field {
    param($Object, [string]$Name, $Default = $null)
    if ($null -eq $Object) { return $Default }
    if ($Object -is [System.Collections.IDictionary]) {
        if ($Object.Contains($Name)) { return $Object[$Name] }
    } elseif ($null -ne $Object.PSObject.Properties[$Name]) {
        return $Object.PSObject.Properties[$Name].Value
    }
    return $Default
}

function Write-Event {
    param([string]$Type, [string]$Text, $Details = $null)
    $event = [ordered]@{ type = $Type; text = $Text; timestamp = [DateTime]::UtcNow.ToString('o') }
    if ($null -ne $Details) { $event.details = $Details }
    [Console]::WriteLine(($event | ConvertTo-Json -Depth 10 -Compress))
}

function Write-JsonAtomic {
    param([string]$Path, $Data)
    $parent = [IO.Path]::GetDirectoryName($Path)
    [IO.Directory]::CreateDirectory($parent) | Out-Null
    $temporary = $Path + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    try {
        [IO.File]::WriteAllText($temporary, ($Data | ConvertTo-Json -Depth 100), $script:Utf8)
        Move-Item -LiteralPath $temporary -Destination $Path -Force
    } finally {
        if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
    }
}

function Get-Hash {
    param([string]$Text)
    $sha = [Security.Cryptography.SHA256]::Create()
    try {
        return ([BitConverter]::ToString($sha.ComputeHash($script:Utf8.GetBytes($Text)))).Replace('-', '').ToLowerInvariant()
    } finally { $sha.Dispose() }
}

function Get-SafeFileName {
    param([string]$Name, [string]$Fallback = 'attachment.bin')
    if ([string]::IsNullOrWhiteSpace($Name)) { $Name = $Fallback }
    $Name = [IO.Path]::GetFileName($Name.Replace('\', '/'))
    $Name = [regex]::Replace($Name, '[\x00-\x1f<>:"/\\|?*]', '_').Trim().TrimEnd('.', ' ')
    if ([string]::IsNullOrWhiteSpace($Name)) { $Name = $Fallback }
    if ($Name -match '^(?i:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])(?:\.|$)') { $Name = '_' + $Name }
    if ($Name.Length -gt 90) {
        $extension = [IO.Path]::GetExtension($Name)
        if ($extension.Length -gt 15) { $extension = '' }
        $Name = $Name.Substring(0, 70) + '_' + (Get-Hash $Name).Substring(0, 8) + $extension
    }
    return $Name
}

function Test-Cancellation {
    if ([IO.File]::Exists((Join-Path $script:ResolvedSpool 'cancel.flag'))) {
        $script:Cancelled = $true
        throw [OperationCanceledException]::new('Export cancelled by user. Existing exported mail is preserved.')
    }
}

function Add-ExportError {
    param([string]$Stage, [string]$Message, [string]$FolderId = '', [string]$MessageId = '', $Diagnostic = $null)
    $entry = [ordered]@{ stage = $Stage; message = $Message; folder_id = $FolderId; message_id = $MessageId }
    if ($null -ne $Diagnostic) { $entry.diagnostic = $Diagnostic }
    $script:Errors.Add($entry)
    Write-Event 'warning' $Message @{ stage = $Stage; folder_id = $FolderId; message_id = $MessageId }
}

function Protect-DiagnosticText {
    param([string]$Text, [int]$Limit = 6000)
    if (-not $Text) { return '' }
    $safe = [regex]::Replace($Text, '(?i)\bBearer\s+[^\s,;"'']+', 'Bearer [redacted]')
    $safe = [regex]::Replace($safe, '[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}\.[A-Za-z0-9_-]{10,}', '[redacted JWT]')
    $safe = [regex]::Replace($safe, '(?i)\b(access_token|refresh_token|id_token|client_secret|device_code|user_code)\b["'']?\s*[=:]\s*["'']?[^\s,"'';&]+', '$1=[redacted]')
    $safe = [regex]::Replace($safe, '(?i)(https?://[^\s?"'']+)\?[^\s"'']+', '$1?[redacted query]')
    $safe = [regex]::Replace($safe, '(?i)(enter (?:the )?code\s+)[A-Z0-9]{6,20}', '$1[redacted]')
    if ($safe.Length -gt $Limit) { $safe = $safe.Substring(0, $Limit) + ' [truncated]' }
    return $safe
}

function Get-ExceptionDiagnostic {
    param($ErrorRecord)
    $exception = Get-Field $ErrorRecord 'Exception' $ErrorRecord
    $chain = New-Object 'System.Collections.Generic.List[object]'
    for ($depth = 0; $null -ne $exception -and $depth -lt 8; $depth++) {
        $chain.Add([ordered]@{
            type = $exception.GetType().FullName
            hresult = (Get-Field $exception 'HResult')
            message = (Protect-DiagnosticText ([string](Get-Field $exception 'Message' '')) 3000)
            stack = (Protect-DiagnosticText ([string](Get-Field $exception 'StackTrace' '')) 6000)
        })
        $exception = Get-Field $exception 'InnerException'
    }
    return [ordered]@{
        timestamp = [DateTime]::UtcNow.ToString('o')
        powershell_version = [string]$PSVersionTable.PSVersion
        powershell_edition = [string]$PSVersionTable.PSEdition
        clr_version = [string][Environment]::Version
        error_id = (Protect-DiagnosticText ([string](Get-Field $ErrorRecord 'FullyQualifiedErrorId' '')) 1000)
        script_stack = (Protect-DiagnosticText ([string](Get-Field $ErrorRecord 'ScriptStackTrace' '')) 3000)
        exceptions = @($chain.ToArray())
    }
}

function Test-TransientNetworkError {
    param($ErrorRecord)
    $exception = Get-Field $ErrorRecord 'Exception' $ErrorRecord
    for ($depth = 0; $null -ne $exception -and $depth -lt 8; $depth++) {
        $type = $exception.GetType().FullName
        if ($type -match '(?:^|\.)(HttpRequestException|SocketException|TimeoutException|TaskCanceledException)$') { return $true }
        if ($type -eq 'System.Net.WebException') {
            $status = [string](Get-Field $exception 'Status' '')
            if ($status -in @('ConnectFailure', 'ConnectionClosed', 'NameResolutionFailure', 'ProxyNameResolutionFailure', 'ReceiveFailure', 'SendFailure', 'Timeout', 'KeepAliveFailure', 'PipelineFailure', 'RequestCanceled')) { return $true }
        }
        $exception = Get-Field $exception 'InnerException'
    }
    return $false
}

function Assert-GraphUri {
    param([string]$Uri)
    $parsed = $null
    if (-not [Uri]::TryCreate($Uri, [UriKind]::Absolute, [ref]$parsed)) { throw 'Invalid Microsoft Graph URL.' }
    if ($parsed.Scheme -ne 'https' -or $parsed.Host -ne 'graph.microsoft.com' -or $parsed.Port -ne 443 -or $parsed.UserInfo) {
        throw 'Refusing a URL outside the Microsoft Graph HTTPS service.'
    }
}

function Get-RetrySeconds {
    param($ErrorRecord, [int]$Attempt)
    $delay = [Math]::Min(60, [Math]::Pow(2, $Attempt + 1))
    try {
        $response = $ErrorRecord.Exception.Response
        $retryAfter = $response.Headers.RetryAfter
        if ($null -ne $retryAfter.Delta) { $delay = [Math]::Max(1, $retryAfter.Delta.TotalSeconds) }
        elseif ($null -ne $retryAfter.Date) { $delay = [Math]::Max(1, ($retryAfter.Date.UtcDateTime - [DateTime]::UtcNow).TotalSeconds) }
        elseif ($response.Headers['Retry-After']) {
            $retryNumber = 0
            if ([int]::TryParse([string]$response.Headers['Retry-After'], [ref]$retryNumber)) { $delay = [Math]::Max(1, $retryNumber) }
        }
    } catch { }
    return [int][Math]::Ceiling($delay)
}

function Get-HttpStatus {
    param($ErrorRecord)
    $exception = Get-Field $ErrorRecord 'Exception' $ErrorRecord
    for ($depth = 0; $null -ne $exception -and $depth -lt 8; $depth++) {
        foreach ($candidate in @(
            (Get-Field $exception 'ResponseStatusCode'),
            (Get-Field (Get-Field $exception 'Response') 'StatusCode'),
            (Get-Field $exception 'StatusCode')
        )) {
            try { if ($null -ne $candidate) { return [int]$candidate } } catch { }
        }
        $exception = Get-Field $exception 'InnerException'
    }
    $text = [string]$ErrorRecord
    if ($text -match '(?:HTTP|Status(?:Code)?)[^0-9]{0,30}(408|429|500|502|503|504)') { return [int]$Matches[1] }
    return 0
}

function Invoke-GraphGet {
    param([string]$Uri, [string]$OutputFile)
    Assert-GraphUri $Uri
    for ($attempt = 0; $attempt -lt 6; $attempt++) {
        Test-Cancellation
        try {
            if ($null -ne $script:LongWaitGraphCredential) { Update-LongWaitGraphSessionToken }
            if ($OutputFile) {
                $temporary = $OutputFile + '.download'
                if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
                Invoke-MgGraphRequest -Method GET -Uri $Uri -Headers $script:GraphHeaders -OutputFilePath $temporary -ErrorAction Stop | Out-Null
                if (-not [IO.File]::Exists($temporary)) { throw 'The Graph response did not create the requested file.' }
                Move-Item -LiteralPath $temporary -Destination $OutputFile -Force
                return
            }
            $json = Invoke-MgGraphRequest -Method GET -Uri $Uri -Headers $script:GraphHeaders -OutputType JSON -ErrorAction Stop
            if ($json -is [string]) { return ($json | ConvertFrom-Json) }
            return $json
        } catch {
            if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
            $httpStatus = Get-HttpStatus $_
            $retryable = $httpStatus -in @(408, 429, 500, 502, 503, 504) -or ($httpStatus -eq 0 -and (Test-TransientNetworkError $_))
            if (-not $retryable -or $attempt -eq 5) { throw }
            $seconds = Get-RetrySeconds $_ $attempt
            Write-Event 'retry' ('Graph is temporarily busy. Retrying in {0} seconds.' -f $seconds) @{ status = $httpStatus }
            for ($second = 0; $second -lt $seconds; $second++) { Start-Sleep -Seconds 1; Test-Cancellation }
        }
    }
}

function Get-GraphCollection {
    param([string]$Uri)
    $seenPages = New-Object 'System.Collections.Generic.HashSet[string]'
    while ($Uri) {
        if (-not $seenPages.Add($Uri)) { throw 'Graph returned a repeated pagination URL; collection may be incomplete.' }
        $response = Invoke-GraphGet $Uri
        foreach ($entry in @(Get-Field $response 'value' @())) { if ($null -ne $entry) { Write-Output $entry } }
        $Uri = [string](Get-Field $response '@odata.nextLink' '')
    }
}

function Get-MailFolders {
    param($Account)
    # mailFolders lists children only; include messages placed directly in the hierarchy root.
    try {
        $root = Invoke-GraphGet ($script:GraphBase + '/me/mailFolders/msgfolderroot?$select=id,displayName,parentFolderId,totalItemCount,unreadItemCount,isHidden')
        $script:Folders.Add([ordered]@{
            id = [string](Get-Field $root 'id'); displayName = '(Mailbox root)'; path = '(Mailbox root)'
            account_id = $Account.id; account = $Account; parentFolderId = $null
            childFolderCount = 0; totalItemCount = (Get-Field $root 'totalItemCount' 0)
            unreadItemCount = (Get-Field $root 'unreadItemCount' 0); isHidden = $false
            enumerated = 0; exported = 0; failed = 0; status = 'pending'
        })
    } catch {
        if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
            if (Test-TransientNetworkError $_) { throw }
        Add-ExportError 'folders' ('Unable to read mailbox root: ' + $_.Exception.Message) 'msgfolderroot'
    }
    $pending = New-Object 'System.Collections.Generic.Queue[object]'
    $pending.Enqueue(@{ uri = $script:GraphBase + '/me/mailFolders?includeHiddenFolders=true&$top=100&$select=id,displayName,parentFolderId,childFolderCount,totalItemCount,unreadItemCount,isHidden'; path = '' })
    $seenFolders = New-Object 'System.Collections.Generic.HashSet[string]'
    while ($pending.Count -gt 0) {
        Test-Cancellation
        $request = $pending.Dequeue()
        try {
            $children = @(Get-GraphCollection $request.uri)
            foreach ($folder in $children) {
                $id = [string](Get-Field $folder 'id' '')
                if (-not $id -or -not $seenFolders.Add($id)) { continue }
                $displayName = [string](Get-Field $folder 'displayName' '(unnamed)')
                $path = $displayName
                if ($request.path) { $path = $request.path + '/' + $displayName }
                $record = [ordered]@{
                    id = $id; displayName = $displayName; path = $path
                    account_id = $Account.id; account = $Account
                    parentFolderId = (Get-Field $folder 'parentFolderId')
                    childFolderCount = (Get-Field $folder 'childFolderCount' 0)
                    totalItemCount = (Get-Field $folder 'totalItemCount' 0)
                    unreadItemCount = (Get-Field $folder 'unreadItemCount' 0)
                    isHidden = (Get-Field $folder 'isHidden' $false)
                    enumerated = 0; exported = 0; failed = 0; status = 'pending'
                }
                $script:Folders.Add($record)
                # Always inspect children. This also avoids depending on stale childFolderCount.
                $encoded = [Uri]::EscapeDataString($id)
                $pending.Enqueue(@{ uri = $script:GraphBase + '/me/mailFolders/' + $encoded + '/childFolders?includeHiddenFolders=true&$top=100&$select=id,displayName,parentFolderId,childFolderCount,totalItemCount,unreadItemCount,isHidden'; path = $path })
            }
        } catch {
            if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
            if (Test-TransientNetworkError $_) { throw }
            Add-ExportError 'folders' ('Unable to enumerate folders: ' + $_.Exception.Message) ([string]$request.path)
        }
    }
}

function Test-ReusableRecord {
    param([string]$Path, $Message)
    if (-not [IO.File]::Exists($Path)) { return $false }
    try {
        $record = [IO.File]::ReadAllText($Path, $script:Utf8) | ConvertFrom-Json
        if (-not (Get-Field $record 'complete' $false)) { return $false }
        $oldMessage = Get-Field $record 'message'
        $oldKey = [string](Get-Field $oldMessage 'changeKey' '')
        $newKey = [string](Get-Field $Message 'changeKey' '')
        if (-not $newKey -or $oldKey -ne $newKey) { return $false }
        # A move must update the persisted folder metadata, even if the item key was retained.
        if ((Get-Field $oldMessage 'parentFolderId') -ne (Get-Field $Message 'parentFolderId')) { return $false }
        $mimePath = [string](Get-Field $record 'mime_path' '')
        if (-not $mimePath -or -not [IO.File]::Exists($mimePath)) { return $false }
        foreach ($attachment in @(Get-Field $record 'attachment_files' @())) {
            $pathValue = [string](Get-Field $attachment 'path' '')
            if (-not $pathValue -or -not [IO.File]::Exists($pathValue)) { return $false }
        }
        return $true
    } catch { return $false }
}

function Export-OneMessage {
    param($Account, $Folder, $Message)
    Test-Cancellation
    $id = [string](Get-Field $Message 'id' '')
    if (-not $id) { throw 'Graph returned a message without an id.' }
    $key = Get-Hash ($Account.id + [char]0 + $id)
    [void]$script:RecordKeys.Add($key)
    $directory = Join-Path (Join-Path $script:ResolvedSpool 'messages') $key
    [IO.Directory]::CreateDirectory($directory) | Out-Null
    $recordPath = Join-Path $directory 'record.json'
    if (Test-ReusableRecord $recordPath $Message) {
        # Folder names may have changed without changing the message changeKey.
        $record = [IO.File]::ReadAllText($recordPath, $script:Utf8) | ConvertFrom-Json
        $record.folder = $Folder
        $record.account = $Account
        $record.exported_at = [DateTime]::UtcNow.ToString('o')
        Write-JsonAtomic $recordPath $record
        $script:Counts.reused++
        return
    }
    $messageErrors = New-Object 'System.Collections.Generic.List[object]'
    $files = New-Object 'System.Collections.Generic.List[object]'
    $encodedId = [Uri]::EscapeDataString($id)
    $baseUri = $script:GraphBase + '/me/messages/' + $encodedId
    $mimePath = Join-Path $directory 'message.eml'
    try {
        Invoke-GraphGet ($baseUri + '/$value') $mimePath
        if ((Get-Item -LiteralPath $mimePath).Length -eq 0) { throw 'Graph returned an empty MIME response.' }
    }
    catch {
        if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
            if (Test-TransientNetworkError $_) { throw }
        $mimePath = $null
        $messageErrors.Add(@{ stage = 'mime'; message = $_.Exception.Message; diagnostic = (Get-ExceptionDiagnostic $_) })
    }
    try {
        $attachmentIndex = 0
        # hasAttachments excludes inline-only items, so always enumerate the collection.
        foreach ($attachment in @(Get-GraphCollection ($baseUri + '/attachments?$top=100'))) {
            Test-Cancellation
            $attachmentIndex++
            $attachmentId = [string](Get-Field $attachment 'id' '')
            $type = [string](Get-Field $attachment '@odata.type' '')
            $name = [string](Get-Field $attachment 'name' 'attachment.bin')
            $file = [ordered]@{
                id = $attachmentId; name = $name; path = $null
                contentType = (Get-Field $attachment 'contentType')
                size = (Get-Field $attachment 'size')
                isInline = (Get-Field $attachment 'isInline' $false)
                contentId = (Get-Field $attachment 'contentId')
                type = $type
            }
            if ($type -eq '#microsoft.graph.referenceAttachment') {
                $file.error = 'Cloud reference attachment: linked file not downloaded; Mail.Read does not grant access to its cloud storage.'
                $file.metadata = $attachment
                $script:Counts.reference_attachments++
                $script:Counts.attachment_failures++
                $messageErrors.Add(@{ stage = 'attachment'; id = $attachmentId; message = $file.error })
                $files.Add($file)
                continue
            }
            try {
                if (-not $attachmentId) { throw 'Attachment has no id.' }
                $safeName = Get-SafeFileName $name
                if ($type -eq '#microsoft.graph.itemAttachment' -and -not [IO.Path]::GetExtension($safeName)) { $safeName += '.eml' }
                $attachmentDirectory = Join-Path $directory 'attachments'
                [IO.Directory]::CreateDirectory($attachmentDirectory) | Out-Null
                $fileName = '{0:D4}_{1}_{2}' -f $attachmentIndex, (Get-Hash $attachmentId).Substring(0, 10), $safeName
                $destination = Join-Path $attachmentDirectory $fileName
                $encodedAttachment = [Uri]::EscapeDataString($attachmentId)
                Invoke-GraphGet ($baseUri + '/attachments/' + $encodedAttachment + '/$value') $destination
                $file.path = $destination
            } catch {
                if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
            if (Test-TransientNetworkError $_) { throw }
                $file.error = $_.Exception.Message
                $script:Counts.attachment_failures++
                $messageErrors.Add(@{ stage = 'attachment'; id = $attachmentId; message = $_.Exception.Message; diagnostic = (Get-ExceptionDiagnostic $_) })
            }
            $files.Add($file)
        }
    } catch {
        if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
            if (Test-TransientNetworkError $_) { throw }
        $messageErrors.Add(@{ stage = 'attachment_list'; message = $_.Exception.Message; diagnostic = (Get-ExceptionDiagnostic $_) })
    }
    $record = [ordered]@{
        schema_version = 1; source = 'Microsoft Graph'; account = $Account; folder = $Folder; message = $Message
        mime_path = $mimePath; original_path = $null; attachment_files = @($files.ToArray())
        errors = @($messageErrors.ToArray()); complete = ($messageErrors.Count -eq 0)
        exported_at = [DateTime]::UtcNow.ToString('o')
    }
    Write-JsonAtomic $recordPath $record
    $script:Counts.exported++
    if ($messageErrors.Count -gt 0) {
        foreach ($failure in $messageErrors) { Add-ExportError $failure.stage ([string]$failure.message) $Folder.id $id (Get-Field $failure 'diagnostic') }
        $Folder.failed++
    }
}

function Export-FolderMessages {
    param($Account, $Folder)
    Write-Event 'folder' ('Exporting folder: ' + $Folder.path) @{ folder_id = $Folder.id; expected_items = $Folder.totalItemCount }
    $Folder.status = 'running'
    $encodedFolder = [Uri]::EscapeDataString($Folder.id)
    $select = 'id,changeKey,parentFolderId,internetMessageId,conversationId,conversationIndex,subject,body,bodyPreview,from,sender,toRecipients,ccRecipients,bccRecipients,replyTo,receivedDateTime,sentDateTime,createdDateTime,lastModifiedDateTime,hasAttachments,isRead,isDraft,importance,categories,webLink,internetMessageHeaders'
    $uri = $script:GraphBase + '/me/mailFolders/' + $encodedFolder + '/messages?$top=50&$select=' + $select
    $seenPages = New-Object 'System.Collections.Generic.HashSet[string]'
    try {
        while ($uri) {
            Test-Cancellation
            if (-not $seenPages.Add($uri)) { throw 'Graph repeated a messages pagination URL.' }
            $response = Invoke-GraphGet $uri
            foreach ($message in @(Get-Field $response 'value' @())) {
                if ($null -eq $message) { continue }
                $script:Counts.enumerated++
                $Folder.enumerated++
                try {
                    Export-OneMessage $Account $Folder $message
                    $Folder.exported++
                } catch {
                    if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
            if (Test-TransientNetworkError $_) { throw }
                    $Folder.failed++
                    $script:Counts.failed++
                    Add-ExportError 'message' ('Unable to export message: ' + $_.Exception.Message) $Folder.id ([string](Get-Field $message 'id' ''))
                }
            }
            Write-Event 'progress' ('Enumerated {0} messages; wrote {1}; reused {2}.' -f $script:Counts.enumerated, $script:Counts.exported, $script:Counts.reused) $script:Counts
            $uri = [string](Get-Field $response '@odata.nextLink' '')
        }
        if ($Folder.failed -gt 0) { $Folder.status = 'partial' } else { $Folder.status = 'complete' }
    } catch {
        $Folder.status = 'partial'
        if ($script:Cancelled) { throw }
            if (Test-GraphSilentAuthenticationRequired $_) { throw }
            if (Test-TransientNetworkError $_) { throw }
        Add-ExportError 'messages' ('Unable to finish folder: ' + $_.Exception.Message) $Folder.id
    }
}

function Write-ExportManifest {
    param([string]$Status)
    $manifest = [ordered]@{
        schema_version = 1; source = 'Microsoft Graph'; status = $Status
        started_at = $script:Started; finished_at = [DateTime]::UtcNow.ToString('o')
        accounts = @($script:Accounts.ToArray()); folders = @($script:Folders.ToArray())
        errors = @($script:Errors.ToArray()); counts = $script:Counts
        record_keys = @($script:RecordKeys)
        scope = 'All folders (including hidden) exposed by Microsoft Graph v1.0 for the signed-in primary mailbox. This is an export, not a deletion mirror.'
        limitations = @(
            'Online archive mailboxes, shared/delegated mailboxes, public folders, permanently deleted/recoverable items, and historical versions are outside this exporter scope.'
            'Tenant policy or Microsoft service restrictions can deny access. This tool does not bypass account permissions.'
            'Mailbox changes during pagination may affect counts; rerun to refresh. Previously exported records are preserved.'
            'Cloud-reference attachment metadata is saved; external linked files are not downloaded. Attachment failures make this run partial.'
        )
    }
    Write-JsonAtomic (Join-Path $script:ResolvedSpool 'manifest.json') $manifest
}

function Get-ConnectParameters {
    param([string]$Mode = 'DeviceCode', [string]$ApplicationId, [string]$DirectoryId, [bool]$RememberLogin = $true, [bool]$RequireSilent = $false)
    $parameters = @{ Scopes = @('User.Read', 'Mail.Read'); ContextScope = 'Process'; NoWelcome = $true; ErrorAction = 'Stop'; RememberLogin = $RememberLogin; RequireSilent = $RequireSilent }
    if ($Mode -eq 'DeviceCode') { $parameters.UseDeviceAuthentication = $true }
    if ($ApplicationId) { $parameters.ClientId = $ApplicationId }
    if ($DirectoryId) { $parameters.TenantId = $DirectoryId }
    return $parameters
}

function Connect-GraphAccount {
    param([hashtable]$Parameters)
    # The SDK emits device-code instructions on the success stream. Out-Null or
    # variable capture would hide the code while Connect-MgGraph waits for login.
    try {
        if (Get-Field $Parameters 'UseDeviceAuthentication' $false) {
            Connect-GraphAccountLongWait -Parameters $Parameters
        } else {
            if (Get-Field $Parameters 'RequireSilent' $false) { throw [Security.Authentication.AuthenticationException]::new('OUTLOOK_AUTH_INTERACTION_REQUIRED: Silent background authentication uses DeviceCode mode with the saved encrypted cache; WAM interactive mode is disabled.') }
            $sdkParameters = $Parameters.Clone()
            $sdkParameters.Remove('RememberLogin')
            $sdkParameters.Remove('RequireSilent')
            Connect-MgGraph @sdkParameters | ForEach-Object {
                if ($_ -is [string]) { [Console]::WriteLine($_) }
            }
        }
    } catch {
        $authenticationError = $_
        $diagnostic = Get-ExceptionDiagnostic $authenticationError
        try {
            $diagnosticPath = Join-Path $script:ResolvedSpool 'authentication-diagnostic.json'
            Write-JsonAtomic $diagnosticPath $diagnostic
            Write-Event 'authentication_diagnostic' 'Authentication failed. Redacted exception details were saved locally.' @{ path = $diagnosticPath; exception_type = $diagnostic.exceptions[0].type }
        } catch { }
        throw $authenticationError
    }
}

function Invoke-PostExportWatch {
    param($Account, [string]$BaselineSpool, [string]$SinceUtc)
    # This function runs after the baseline manifest is durable. Watch library
    # initialization resets script-level counters; keep baseline values local.
    $savedBaselineSpool = [IO.Path]::GetFullPath($BaselineSpool)
    $watchSpoolPath = Join-Path ([IO.Path]::GetDirectoryName($savedBaselineSpool)) 'watch'
    $savedAccount = $Account
    $savedNoRememberLogin = [bool]$NoRememberLogin
    $savedRequireSilent = [bool]$RequireSilent
    $watchStartSince = $SinceUtc
    if (-not $watchStartSince) { $watchStartSince = $script:Started }
    try {
        if ([IO.File]::Exists((Join-Path $savedBaselineSpool 'cancel.flag'))) {
            return @{ status = 'cancelled'; exit_code = 2; spool = $savedBaselineSpool }
        }
        $oldWatchCancel = Join-Path $watchSpoolPath 'cancel.flag'
        if ([IO.File]::Exists($oldWatchCancel)) {
            $historyDirectory = Join-Path $watchSpoolPath 'history'
            [IO.Directory]::CreateDirectory($historyDirectory) | Out-Null
            Move-Item -LiteralPath $oldWatchCancel -Destination (Join-Path $historyDirectory (([guid]::NewGuid().ToString('N')) + '-cancel.flag'))
        }
        Write-Event 'watch_started' 'Full-history enumeration ended. Starting recent-mail watch using the same signed-in session.' @{ spool = $watchSpoolPath; baseline_spool = $savedBaselineSpool }
        . (Join-Path $PSScriptRoot 'watch_graph.ps1') -SpoolRoot $watchSpoolPath -StartUtc $watchStartSince -NoRememberLogin:$savedNoRememberLogin -RequireSilent:$savedRequireSilent -LibraryOnly
        return (Start-WatchUsingCurrentGraphSession -Account $savedAccount)
    } catch {
        # Never let a watch initialization/runtime failure rewrite baseline state.
        $watchFailure = Get-ExceptionDiagnostic $_
        try {
            [IO.Directory]::CreateDirectory($watchSpoolPath) | Out-Null
            Write-JsonAtomic (Join-Path $watchSpoolPath 'transition-diagnostic.json') $watchFailure
        } catch { }
        Write-Event 'watch_failed' 'The historical export is preserved. Recent-mail watch could not start or stopped with an error.' @{ spool = $watchSpoolPath; baseline_spool = $savedBaselineSpool; exception_type = $watchFailure.exceptions[0].type }
        if (Test-GraphSilentAuthenticationRequired $_) { return @{ status = 'authentication_required'; exit_code = 3; spool = $watchSpoolPath } }
        return @{ status = 'partial'; exit_code = 2; spool = $watchSpoolPath }
    } finally {
        $script:ResolvedSpool = $savedBaselineSpool
    }
}

. (Join-Path $PSScriptRoot 'auth_long_wait.ps1')

if ($LibraryOnly) { return }

$script:ResolvedSpool = [IO.Path]::GetFullPath($SpoolRoot)
[IO.Directory]::CreateDirectory($script:ResolvedSpool) | Out-Null
[IO.Directory]::CreateDirectory((Join-Path $script:ResolvedSpool 'messages')) | Out-Null
$connected = $false
$exitCode = 3
try {
    Test-Cancellation
    $moduleRoot = Join-Path $PSScriptRoot 'modules'
    $manifests = @(Get-ChildItem -LiteralPath $moduleRoot -Filter 'Microsoft.Graph.Authentication.psd1' -Recurse -File -ErrorAction SilentlyContinue | Sort-Object FullName -Descending)
    if ($manifests.Count -gt 0) { Import-Module $manifests[0].FullName -ErrorAction Stop }
    else { Import-Module Microsoft.Graph.Authentication -ErrorAction Stop }
    if ($RequireSilent) {
        Write-Event 'authentication' 'Using the saved Microsoft account and encrypted cache. This background worker will not issue a device code.'
    } elseif ($AuthMode -eq 'DeviceCode') {
        Write-Event 'authentication' 'Use the Microsoft device sign-in URL and code printed below. Requested scopes: User.Read and Mail.Read (read only).'
    } else {
        Write-Event 'authentication' 'Complete the Microsoft sign-in window. Requested scopes: User.Read and Mail.Read (read only).'
    }
    $connect = Get-ConnectParameters $AuthMode $ClientId $TenantId (-not [bool]$NoRememberLogin) ([bool]$RequireSilent)
    Connect-GraphAccount $connect
    $connected = $true
    $user = Invoke-GraphGet ($script:GraphBase + '/me?$select=id,displayName,mail,userPrincipalName')
    $email = [string](Get-Field $user 'mail' '')
    if (-not $email) { $email = [string](Get-Field $user 'userPrincipalName' '') }
    $account = [ordered]@{ id = [string](Get-Field $user 'id' ''); email = $email; displayName = [string](Get-Field $user 'displayName' ''); source = 'Microsoft Graph' }
    if (-not $account.id) { throw 'Microsoft Graph returned no account identifier.' }
    $script:Accounts.Add($account)
    Write-Event 'account' ('Connected: ' + $email)
    $exitCode = 2
    Get-MailFolders $account
    foreach ($folder in $script:Folders) { Export-FolderMessages $account $folder }
    $baselineStatus = 'partial'
    if ($script:Errors.Count -eq 0) { $exitCode = 0; $baselineStatus = 'complete' }
    Write-ExportManifest $baselineStatus
    Write-Event 'baseline_complete' 'Full-history enumeration has ended; inspect its saved status for completeness.' @{ spool = $script:ResolvedSpool; status = $baselineStatus; counts = $script:Counts }
    if ($WatchAfterExport) {
        $baselineSpool = $script:ResolvedSpool
        $baselineAccount = $account
        $watchResult = Invoke-PostExportWatch -Account $baselineAccount -BaselineSpool $baselineSpool
        $script:ResolvedSpool = $baselineSpool
        $exitCode = [int](Get-Field $watchResult 'exit_code' 2)
    }
} catch {
    if ($script:Cancelled) {
        Add-ExportError 'cancelled' 'Export cancelled. Existing records have been preserved.'
        Write-ExportManifest 'cancelled'
        $exitCode = 2
    } elseif (Test-GraphSilentAuthenticationRequired $_) {
        Add-ExportError 'authentication_required' $_.Exception.Message
        Write-ExportManifest 'authentication_required'
        $exitCode = 3
    } elseif (Test-TransientNetworkError $_) {
        Add-ExportError 'temporary_network_failure' $_.Exception.Message
        Write-ExportManifest 'temporary_network_failure'
        $exitCode = 75
    } else {
        Add-ExportError 'fatal' $_.Exception.Message
        if ($exitCode -eq 3) { Write-ExportManifest 'authentication_or_setup_required' }
        else { Write-ExportManifest 'partial' }
    }
} finally {
    if ($connected) { try { Disconnect-MgGraph -ErrorAction SilentlyContinue | Out-Null } catch { } }
}
Write-Event 'finished' ('Export finished with exit code {0}.' -f $exitCode) @{ exit_code = $exitCode; spool = $script:ResolvedSpool }
exit $exitCode
