<#
Read-only classic Outlook export. Requires a configured classic Outlook profile.
No messages are sent, changed, moved, deleted, or marked as read.
The scope is the items accessible in Outlook stores, not a server completeness claim.
#>
[CmdletBinding()]
param(
    [Parameter(Mandatory=$true)][string]$SpoolRoot,
    [string]$StoreId = ''
)
$ErrorActionPreference = 'Stop'
$ProgressPreference = 'SilentlyContinue'
[Console]::OutputEncoding = New-Object System.Text.UTF8Encoding($false)
$script:Utf8 = New-Object System.Text.UTF8Encoding($false)
$script:Root = [IO.Path]::GetFullPath($SpoolRoot)
[IO.Directory]::CreateDirectory($script:Root) | Out-Null
[IO.Directory]::CreateDirectory((Join-Path $script:Root 'messages')) | Out-Null
$script:Errors = New-Object 'System.Collections.Generic.List[object]'
$script:Folders = New-Object 'System.Collections.Generic.List[object]'
$script:Accounts = New-Object 'System.Collections.Generic.List[object]'
$script:RecordKeys = New-Object 'System.Collections.Generic.List[string]'
$script:Exported = 0
$script:Skipped = 0
$script:Cancelled = $false
$script:Started = [DateTime]::UtcNow.ToString('o')

function Write-Event([string]$Type, $Data) {
    $description = switch ($Type) {
        'folder' { 'Reading Outlook folder: ' + $Data.path }
        'progress' { 'Exported ' + $Data.exported + ' messages; errors: ' + $Data.errors }
        'result' { $Data.status + ': ' + $Data.reason }
        default { $Type }
    }
    [Console]::WriteLine((@{type=$Type; text=$description; data=$Data} | ConvertTo-Json -Depth 12 -Compress))
}
function Write-JsonAtomic([string]$Path, $Value) {
    $temporary = $Path + '.tmp'
    [IO.File]::WriteAllText($temporary, ($Value | ConvertTo-Json -Depth 40), $script:Utf8)
    if ([IO.File]::Exists($Path)) {
        # Windows PowerShell 5.1 binds a null string backup path as an empty path.
        $backup = $Path + '.bak'
        [IO.File]::Replace($temporary, $Path, $backup)
        if ([IO.File]::Exists($backup)) { [IO.File]::Delete($backup) }
    }
    else { [IO.File]::Move($temporary, $Path) }
}
function Get-Hash([string]$Value) {
    $sha = [Security.Cryptography.SHA256]::Create()
    try { return ([BitConverter]::ToString($sha.ComputeHash($script:Utf8.GetBytes($Value)))).Replace('-','').ToLowerInvariant() }
    finally { $sha.Dispose() }
}
function Release-Com($Value) {
    if ($null -ne $Value -and [Runtime.InteropServices.Marshal]::IsComObject($Value)) {
        try { [Runtime.InteropServices.Marshal]::ReleaseComObject($Value) | Out-Null } catch {}
    }
}
function Test-Cancelled {
    if ([IO.File]::Exists((Join-Path $script:Root 'cancel.flag'))) { $script:Cancelled = $true }
    return $script:Cancelled
}
function Read-Prop($Object, [string]$Name, $Default=$null) {
    try { $value = $Object.$Name; if ($null -ne $value) { return $value } } catch {}
    return $Default
}
function Read-MAPI($Object, [string]$Tag) {
    $accessor = $null
    try { $accessor = $Object.PropertyAccessor; return $accessor.GetProperty('http://schemas.microsoft.com/mapi/proptag/' + $Tag) }
    catch { return $null }
    finally { Release-Com $accessor }
}
function Get-DateText($Value) {
    if ($null -eq $Value) { return $null }
    try {
        $stamp = [DateTime]$Value
        if ($stamp.Year -gt 2200 -or $stamp.Year -lt 1900) { return $null }
        return $stamp.ToUniversalTime().ToString('o')
    } catch { return $null }
}
function Get-Address($Entry, [string]$Fallback='') {
    if ($null -eq $Entry) { return $Fallback }
    $email = Read-MAPI $Entry '0x39FE001E'
    if ($email) { return [string]$email }
    if ((Read-Prop $Entry 'Type' '') -eq 'EX') {
        $exchange = $null
        try { $exchange = $Entry.GetExchangeUser(); $email = Read-Prop $exchange 'PrimarySmtpAddress' ''; if ($email) { return [string]$email } } catch {}
        finally { Release-Com $exchange }
        try { $exchange = $Entry.GetExchangeDistributionList(); $email = Read-Prop $exchange 'PrimarySmtpAddress' ''; if ($email) { return [string]$email } } catch {}
        finally { Release-Com $exchange }
    }
    $email = Read-Prop $Entry 'Address' ''
    if ($email) { return [string]$email }
    return $Fallback
}
function Safe-Name([string]$Name, [int]$Index, [int]$MaxLength=110) {
    $clean = [Regex]::Replace($Name, '[\x00-\x1f<>:"/\\|?*]', '_').Trim().TrimEnd('.')
    if (-not $clean) { $clean = 'attachment' }
    $MaxLength = [Math]::Max(8, $MaxLength - 5)
    if ($clean.Length -gt $MaxLength) { $clean = $clean.Substring(0,$MaxLength).TrimEnd(' ','.') }
    return ('{0:d4}_{1}' -f $Index, $clean)
}
function Add-Error([string]$Stage, [string]$Id, [string]$Message) {
    $script:Errors.Add(@{stage=$Stage; id=$Id; message=$Message})
}
function Export-Message($Item, $Account, $FolderInfo) {
    $entry = [string](Read-Prop $Item 'EntryID' '')
    if (-not $entry) { throw 'Outlook item has no EntryID; save or synchronize it in Outlook first.' }
    $sourceId = $Account.id + ':' + $entry
    $key = Get-Hash $sourceId
    $directory = Join-Path (Join-Path $script:Root 'messages') $key
    [IO.Directory]::CreateDirectory($directory) | Out-Null
    $recordErrors = New-Object 'System.Collections.Generic.List[object]'
    $senderEntry = $null
    try { $senderEntry = Read-Prop $Item 'Sender'; $senderAddress = Get-Address $senderEntry ([string](Read-Prop $Item 'SenderEmailAddress' '')) }
    finally { Release-Com $senderEntry }
    $sender = @{emailAddress=@{name=[string](Read-Prop $Item 'SenderName' ''); address=$senderAddress}}
    $to = New-Object 'System.Collections.Generic.List[object]'
    $cc = New-Object 'System.Collections.Generic.List[object]'
    $bcc = New-Object 'System.Collections.Generic.List[object]'
    $recipients = $null
    try {
        $recipients = $Item.Recipients
        for ($number=1; $number -le $recipients.Count; $number++) {
            $recipient=$null; $addressEntry=$null
            try {
                $recipient = $recipients.Item($number)
                $addressEntry = Read-Prop $recipient 'AddressEntry'
                $address = Get-Address $addressEntry ([string](Read-Prop $recipient 'Address' ''))
                $data = @{emailAddress=@{name=[string](Read-Prop $recipient 'Name' ''); address=$address}}
                switch ([int](Read-Prop $recipient 'Type' 1)) { 2 {$cc.Add($data)} 3 {$bcc.Add($data)} default {$to.Add($data)} }
            } catch { $recordErrors.Add(@{stage='recipient'; message=$_.Exception.Message}) }
            finally { Release-Com $addressEntry; Release-Com $recipient }
        }
    } catch { $recordErrors.Add(@{stage='recipients'; message=$_.Exception.Message}) }
    finally { Release-Com $recipients }
    $body = ''; $html = ''
    try { $body = [string]$Item.Body } catch { $recordErrors.Add(@{stage='body'; message=$_.Exception.Message}) }
    try { $html = [string]$Item.HTMLBody } catch { if (-not $body) { $recordErrors.Add(@{stage='html_body'; message=$_.Exception.Message}) } }
    $files = New-Object 'System.Collections.Generic.List[object]'
    $attachmentCollection = $null
    $attachmentCount = 0
    try {
        $attachmentCollection = $Item.Attachments
        $attachmentCount = [int]$attachmentCollection.Count
        if ($attachmentCount -gt 0) { [IO.Directory]::CreateDirectory((Join-Path $directory 'attachments')) | Out-Null }
        for ($number=1; $number -le $attachmentCount; $number++) {
            $attachment = $null
            $file = @{id=[string]$number; name=''; path=$null; size=0; contentType='application/octet-stream'; isInline=$false}
            try {
                $attachment = $attachmentCollection.Item($number)
                $file.name = [string](Read-Prop $attachment 'FileName' ('attachment-' + $number))
                $file.size = [long](Read-Prop $attachment 'Size' 0)
                $contentId = Read-MAPI $attachment '0x3712001F'
                if ($contentId) { $file.contentId=[string]$contentId; $file.isInline=$true }
                $mime = Read-MAPI $attachment '0x370E001F'
                if ($mime) { $file.contentType=[string]$mime }
                $attachmentDirectory = Join-Path $directory 'attachments'
                $available = 240 - $attachmentDirectory.Length - 1
                if ($available -lt 14) { throw 'Export path is too long for classic Outlook. Choose a shorter archive directory.' }
                $destination = Join-Path $attachmentDirectory (Safe-Name $file.name $number ([Math]::Min(110,$available)))
                $attachment.SaveAsFile($destination)
                $file.path=$destination
            } catch { $file.error=$_.Exception.Message; $recordErrors.Add(@{stage='attachment'; id=[string]$number; message=$_.Exception.Message}) }
            finally { Release-Com $attachment }
            $files.Add($file)
        }
    } catch { $recordErrors.Add(@{stage='attachments'; message=$_.Exception.Message}) }
    finally { Release-Com $attachmentCollection }
    $original = $null
    try { $original = Join-Path $directory 'original.msg'; $Item.SaveAs($original, 9) }
    catch { $original=$null; $recordErrors.Add(@{stage='original_msg'; message=$_.Exception.Message}) }
    $modified = Get-DateText (Read-Prop $Item 'LastModificationTime')
    $message = @{
        id=$sourceId; changeKey=$modified; subject=[string](Read-Prop $Item 'Subject' '');
        internetMessageId=[string](Read-MAPI $Item '0x1035001F');
        conversationId=[string](Read-Prop $Item 'ConversationID' ''); parentFolderId=$FolderInfo.id;
        createdDateTime=(Get-DateText (Read-Prop $Item 'CreationTime'));
        lastModifiedDateTime=$modified; receivedDateTime=(Get-DateText (Read-Prop $Item 'ReceivedTime'));
        sentDateTime=(Get-DateText (Read-Prop $Item 'SentOn'));
        from=$sender; sender=$sender; toRecipients=@($to.ToArray()); ccRecipients=@($cc.ToArray()); bccRecipients=@($bcc.ToArray());
        body=@{contentType='text'; content=$body}; bodyHtml=$html;
        isRead=(-not [bool](Read-Prop $Item 'UnRead' $false)); isDraft=(-not [bool](Read-Prop $Item 'Sent' $true));
        hasAttachments=($attachmentCount -gt 0); attachmentCount=$attachmentCount;
        importance=[int](Read-Prop $Item 'Importance' 1); categories=[string](Read-Prop $Item 'Categories' '');
        outlook=@{entryId=$entry; storeId=$Account.id; messageClass=[string](Read-Prop $Item 'MessageClass' ''); size=[long](Read-Prop $Item 'Size' 0)}
    }
    $record = @{
        source='classic_outlook_com'; account=$Account; folder=$FolderInfo; message=$message;
        mime_path=$null; original_path=$original; attachment_files=@($files.ToArray());
        errors=@($recordErrors.ToArray()); exported_at=[DateTime]::UtcNow.ToString('o'); complete=($recordErrors.Count -eq 0)
    }
    Write-JsonAtomic (Join-Path $directory 'record.json') $record
    $script:RecordKeys.Add($key)
    $script:Exported++
    if ($recordErrors.Count -gt 0) { Add-Error 'message_details' $sourceId ($recordErrors | ConvertTo-Json -Compress -Depth 10) }
    if (($script:Exported % 20) -eq 0) { Write-Event 'progress' @{exported=$script:Exported; errors=$script:Errors.Count} }
}
function Export-Folder($Folder, $Account) {
    if (Test-Cancelled) { return }
    $folderId = $Account.id + ':' + [string](Read-Prop $Folder 'EntryID' '')
    $folderInfo = @{
        id=$folderId; account_id=$Account.id; account=$Account.email;
        displayName=[string](Read-Prop $Folder 'Name' ''); path=[string](Read-Prop $Folder 'FolderPath' '');
        totalItemCount=0; exported=0; skipped_nonmail=0; errors=0
    }
    $script:Folders.Add($folderInfo)
    Write-Event 'folder' @{path=$folderInfo.path; exported=$script:Exported}
    $items=$null; $children=$null
    try {
        $items = $Folder.Items
        $count = [int]$items.Count
        $folderInfo.totalItemCount=$count
        for ($number=1; $number -le $count; $number++) {
            if (Test-Cancelled) { break }
            $item=$null
            try {
                $item=$items.Item($number)
                # Mail, delivery reports, and meeting request/response/cancellation mail.
                # Calendar AppointmentItem (26), contacts and tasks remain outside mail scope.
                if ([int](Read-Prop $item 'Class' 0) -notin @(43,46,53,54,55,56)) { $script:Skipped++; $folderInfo.skipped_nonmail++; continue }
                Export-Message $item $Account $folderInfo
                $folderInfo.exported++
            } catch { $folderInfo.errors++; Add-Error 'message' ($folderId + ':index:' + $number) $_.Exception.Message }
            finally { Release-Com $item }
        }
    } catch { $folderInfo.errors++; Add-Error 'folder_items' $folderId $_.Exception.Message }
    finally { Release-Com $items }
    try {
        $children=$Folder.Folders
        for ($number=1; $number -le $children.Count; $number++) {
            if (Test-Cancelled) { break }
            $child=$null
            try { $child=$children.Item($number); Export-Folder $child $Account }
            catch { Add-Error 'child_folder' ($folderId + ':index:' + $number) $_.Exception.Message }
            finally { Release-Com $child }
        }
    } catch { Add-Error 'folder_children' $folderId $_.Exception.Message }
    finally { Release-Com $children }
}
function Write-Manifest([string]$Status, [string]$Reason='') {
    $manifest=@{
        version=1; source='classic_outlook_com'; source_scope='local_outlook_stores';
        server_completeness='not_verified'; status=$Status; reason=$Reason;
        started_at=$script:Started; completed_at=[DateTime]::UtcNow.ToString('o');
        accounts=@($script:Accounts.ToArray()); folders=@($script:Folders.ToArray());
        record_keys=@($script:RecordKeys.ToArray());
        errors=@($script:Errors.ToArray()); counts=@{exported=$script:Exported; skipped_nonmail=$script:Skipped; errors=$script:Errors.Count};
        scope='local_outlook_stores';
        limitations=@('Mail, delivery report and meeting request/response/cancellation objects are exported. Calendar appointments, contacts, tasks and other nonmail objects are counted as skipped.', 'Offline cached Outlook stores may contain only a portion of server mail. Configure Download email for the past: All and finish synchronization before claiming full server coverage.', 'No mailbox state is changed by this exporter.')
    }
    Write-JsonAtomic (Join-Path $script:Root 'manifest.json') $manifest
    Write-Event 'result' @{status=$Status; exported=$script:Exported; errors=$script:Errors.Count; reason=$Reason}
}

$application=$null; $namespace=$null; $stores=$null
try {
    try { $application=[Runtime.InteropServices.Marshal]::GetActiveObject('Outlook.Application') } catch {}
    if ($null -eq $application) {
        $profileCount=0
        foreach ($profilePath in @('HKCU:\Software\Microsoft\Office\16.0\Outlook\Profiles','HKCU:\Software\Microsoft\Office\15.0\Outlook\Profiles','HKCU:\Software\Microsoft\Windows NT\CurrentVersion\Windows Messaging Subsystem\Profiles')) {
            if (Test-Path $profilePath) { $profileCount += @(Get-ChildItem $profilePath -ErrorAction SilentlyContinue).Count }
        }
        if ($profileCount -eq 0) { Write-Manifest 'auth_required' 'No configured classic Outlook profile. Open classic Outlook, add the mailbox, finish synchronization, then rerun.'; exit 3 }
        $application=New-Object -ComObject Outlook.Application
    }
    $namespace=$application.GetNamespace('MAPI')
    $stores=$namespace.Stores
    $found=$false
    for ($storeNumber=1; $storeNumber -le $stores.Count; $storeNumber++) {
        if (Test-Cancelled) { break }
        $store=$null; $rootFolder=$null
        try {
            $store=$stores.Item($storeNumber)
            $identity=[string]$store.StoreID
            if ($StoreId -and $identity -ne $StoreId) { continue }
            $found=$true
            $account=@{id=$identity; email=''; displayName=[string]$store.DisplayName}
            $accountObjects=$null
            try {
                $accountObjects=$namespace.Accounts
                for ($accountNumber=1; $accountNumber -le $accountObjects.Count; $accountNumber++) {
                    $outlookAccount=$null; $deliveryStore=$null
                    try {
                        $outlookAccount=$accountObjects.Item($accountNumber); $deliveryStore=Read-Prop $outlookAccount 'DeliveryStore'
                        if ($deliveryStore -and ([string]$deliveryStore.StoreID -eq $identity)) { $account.email=[string](Read-Prop $outlookAccount 'SmtpAddress' ''); break }
                    } catch {} finally { Release-Com $deliveryStore; Release-Com $outlookAccount }
                }
            } catch {} finally { Release-Com $accountObjects }
            $script:Accounts.Add($account)
            $rootFolder=$store.GetRootFolder()
            Export-Folder $rootFolder $account
        } catch { Add-Error 'store' ([string]$storeNumber) $_.Exception.Message }
        finally { Release-Com $rootFolder; Release-Com $store }
    }
    if (-not $found) { Add-Error 'stores' $StoreId 'No accessible Outlook store matched the selection.' }
    if ($script:Cancelled) { Write-Manifest 'cancelled' 'User requested cancellation; exported records are retained.'; exit 2 }
    if ($script:Errors.Count -gt 0) { Write-Manifest 'partial' 'Some items or fields could not be exported; inspect errors in manifest.json.'; exit 2 }
    Write-Manifest 'complete' 'All accessible local mail objects in the selected Outlook stores were exported. Server completeness is not verified.'
    exit 0
} catch {
    Add-Error 'fatal' '' $_.Exception.Message
    Write-Manifest 'failed' $_.Exception.Message
    exit 1
} finally {
    Release-Com $stores; Release-Com $namespace; Release-Com $application
}
