# Official Azure.Identity device authentication with a 15-minute cancellation
# window, then the documented Connect-MgGraph -AccessToken entry point.
# Only this application's dedicated OS-encrypted SDK cache is used when the
# user chooses remembered login. No plaintext tokens/passwords are written.

function Get-GraphAuthenticationDirectory {
    return (Join-Path ([Environment]::GetFolderPath('LocalApplicationData')) 'OutlookMailArchive/auth')
}

function Read-GraphAuthenticationRecord {
    param($RecordType, [string]$Path, [string]$ApplicationId, [string]$DirectoryId)
    if (-not [IO.File]::Exists($Path)) { return $null }
    $stream = $null
    try {
        if ((Get-Item -LiteralPath $Path).Length -gt 65536) { throw 'Saved account metadata exceeds the supported size.' }
        $stream = [IO.File]::Open($Path, [IO.FileMode]::Open, [IO.FileAccess]::Read, [IO.FileShare]::Read)
        $method = $RecordType.GetMethod('Deserialize', [type[]]@([IO.Stream], [Threading.CancellationToken]))
        $record = $method.Invoke($null, [object[]]@($stream, [Threading.CancellationToken]::None))
        if ($record.ClientId -ne $ApplicationId) { throw 'Saved account belongs to a different application.' }
        $tenantGuid = [guid]::Empty
        if ([guid]::TryParse($DirectoryId, [ref]$tenantGuid) -and $record.TenantId -ne $DirectoryId) { throw 'Saved account belongs to a different tenant.' }
        return $record
    } catch {
        Write-Event 'authentication_record_warning' 'Saved account metadata could not be reused; Microsoft sign-in may be required.' @{ path = $Path }
        return $null
    } finally { if ($null -ne $stream) { $stream.Dispose() } }
}

function Save-GraphAuthenticationRecord {
    param($Record, [string]$Path)
    $directory = [IO.Path]::GetDirectoryName($Path)
    [IO.Directory]::CreateDirectory($directory) | Out-Null
    $temporary = $Path + '.' + [guid]::NewGuid().ToString('N') + '.tmp'
    $stream = $null
    try {
        $stream = [IO.File]::Open($temporary, [IO.FileMode]::CreateNew, [IO.FileAccess]::Write, [IO.FileShare]::None)
        # AuthenticationRecord's public serialization contains account metadata,
        # not access/refresh tokens. Tokens are persisted only by Azure.Identity.
        $Record.Serialize($stream, [Threading.CancellationToken]::None)
        $stream.Flush($true)
        $stream.Dispose()
        $stream = $null
        Move-Item -LiteralPath $temporary -Destination $Path -Force
    } finally {
        if ($null -ne $stream) { $stream.Dispose() }
        if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) }
    }
}

function New-LongWaitGraphCredential {
    param([hashtable]$Parameters, [bool]$RememberLogin = $true, [string]$RecordDirectory, [switch]$RequireSilent)
    if ($PSVersionTable.PSVersion.Major -lt 7) { throw 'Long-wait Microsoft sign-in requires PowerShell 7 or later.' }
    $scopes = @($Parameters.Scopes)
    if (($scopes | Sort-Object) -join ',' -ne 'Mail.Read,User.Read') { throw 'This mail exporter permits only User.Read and Mail.Read.' }
    $loadContext = [Microsoft.Graph.PowerShell.Authentication.Loader.GraphLoadContextInitializer]::Context
    $identityAssembly = $loadContext.LoadFromAssemblyName([Reflection.AssemblyName]::new('Azure.Identity'))
    $coreAssembly = $loadContext.LoadFromAssemblyName([Reflection.AssemblyName]::new('Azure.Core'))
    $optionsType = $identityAssembly.GetType('Azure.Identity.DeviceCodeCredentialOptions', $true)
    $credentialType = $identityAssembly.GetType('Azure.Identity.DeviceCodeCredential', $true)
    $requestType = $coreAssembly.GetType('Azure.Core.TokenRequestContext', $true)
    $recordType = $identityAssembly.GetType('Azure.Identity.AuthenticationRecord', $true)
    $options = [Activator]::CreateInstance($optionsType)
    $applicationId = [string](Get-Field $Parameters 'ClientId' '')
    if (-not $applicationId) { $applicationId = [Microsoft.Graph.PowerShell.Authentication.AuthContext]::new().ClientId }
    $directoryId = [string](Get-Field $Parameters 'TenantId' 'common')
    if (-not $directoryId) { $directoryId = 'common' }
    $options.ClientId = $applicationId
    $options.TenantId = $directoryId
    $options.AuthorityHost = [Uri]::new('https://login.microsoftonline.com')
    $recordPath = $null
    $recordLoaded = $false
    $cacheOptions = $null
    if ($RememberLogin) {
        $cacheOptions = [Activator]::CreateInstance($identityAssembly.GetType('Azure.Identity.TokenCachePersistenceOptions', $true))
        $cacheOptions.Name = 'OutlookLocalArchive.Graph.v1'
        $cacheOptions.UnsafeAllowUnencryptedStorage = $false
        $options.TokenCachePersistenceOptions = $cacheOptions
        if (-not $RecordDirectory) { $RecordDirectory = Get-GraphAuthenticationDirectory }
        $recordKey = (Get-Hash ($applicationId.ToLowerInvariant() + [char]0 + $directoryId.ToLowerInvariant())).Substring(0, 24)
        $recordPath = Join-Path $RecordDirectory ('authentication-record-' + $recordKey + '.json')
        $record = Read-GraphAuthenticationRecord -RecordType $recordType -Path $recordPath -ApplicationId $applicationId -DirectoryId $directoryId
        if ($null -ne $record) { $options.AuthenticationRecord = $record; $recordLoaded = $true }
    }
    # A saved account first attempts silent cache/refresh. If interaction is
    # required we call AuthenticateAsync explicitly and update its public record.
    $options.DisableAutomaticAuthentication = $recordLoaded -or $RequireSilent

    # Compile a native .NET delegate. Azure invokes it on a worker thread, where
    # a PowerShell scriptblock callback would have no runspace.
    $callbackProperty = $optionsType.GetProperty('DeviceCodeCallback')
    $callbackSignature = $callbackProperty.PropertyType.GetMethod('Invoke')
    $callbackArguments = $callbackSignature.GetParameters()
    $infoParameter = [Linq.Expressions.Expression]::Parameter($callbackArguments[0].ParameterType, 'info')
    $cancelParameter = [Linq.Expressions.Expression]::Parameter($callbackArguments[1].ParameterType, 'cancellation')
    $message = [Linq.Expressions.Expression]::Property($infoParameter, 'Message')
    $consoleMethod = [Console].GetMethod('WriteLine', [type[]]@([string]))
    $writeMessage = [Linq.Expressions.Expression]::Call($consoleMethod, [Linq.Expressions.Expression[]]@($message))
    $completedTask = [Linq.Expressions.Expression]::Property($null, [Threading.Tasks.Task].GetProperty('CompletedTask'))
    $callbackBody = [Linq.Expressions.Expression]::Block([Linq.Expressions.Expression[]]@($writeMessage, $completedTask))
    $callback = [Linq.Expressions.Expression]::Lambda($callbackProperty.PropertyType, $callbackBody, [Linq.Expressions.ParameterExpression[]]@($infoParameter, $cancelParameter)).Compile()
    $callbackProperty.SetValue($options, $callback)
    $credential = $credentialType.GetConstructor([type[]]@($optionsType)).Invoke([object[]]@($options))
    $requestedScopes = [string[]]@('https://graph.microsoft.com/User.Read', 'https://graph.microsoft.com/Mail.Read')
    # The installed Azure.Core version exposes the CAE-enabled five-argument constructor.
    $constructor = $requestType.GetConstructor([type[]]@([string[]], [string], [string], [string], [bool]))
    if ($null -eq $constructor) { throw 'The installed Microsoft SDK lacks the required token request constructor.' }
    $context = $constructor.Invoke([object[]]@($requestedScopes, $null, $null, $directoryId, $true))
    return [pscustomobject]@{ Credential = $credential; RequestContext = $context; Callback = $callback; Scopes = $requestedScopes; AuthWaitSeconds = 900;
        RememberLogin = $RememberLogin; RecordPath = $recordPath; RecordLoaded = $recordLoaded; CacheOptions = $cacheOptions; RequireSilent = [bool]$RequireSilent }
}

function Invoke-LongWaitCredentialOperation {
    param($Credential, $RequestContext, [int]$WaitSeconds = 900, [switch]$Authenticate)
    $cancellation = [Threading.CancellationTokenSource]::new()
    $cancellation.CancelAfter([TimeSpan]::FromSeconds($WaitSeconds))
    try {
        if ($Authenticate) { $operation = $Credential.AuthenticateAsync($RequestContext, $cancellation.Token) }
        else { $operation = $Credential.GetTokenAsync($RequestContext, $cancellation.Token).AsTask() }
        while (-not $operation.IsCompleted) {
            if ([IO.File]::Exists((Join-Path $script:ResolvedSpool 'cancel.flag'))) {
                $script:Cancelled = $true
                $cancellation.Cancel()
                throw [OperationCanceledException]::new('Microsoft sign-in was cancelled by user.')
            }
            Start-Sleep -Milliseconds 200
        }
        return $operation.GetAwaiter().GetResult()
    } finally { $cancellation.Dispose() }
}

function Wait-LongWaitGraphToken {
    param($Credential, $RequestContext, [int]$WaitSeconds = 900)
    return (Invoke-LongWaitCredentialOperation -Credential $Credential -RequestContext $RequestContext -WaitSeconds $WaitSeconds)
}

function Wait-LongWaitGraphAuthentication {
    param($Credential, $RequestContext, [int]$WaitSeconds = 900)
    return (Invoke-LongWaitCredentialOperation -Credential $Credential -RequestContext $RequestContext -WaitSeconds $WaitSeconds -Authenticate)
}

function Test-GraphInteractionRequired {
    param($ErrorRecord)
    $exception = Get-Field $ErrorRecord 'Exception' $ErrorRecord
    for ($depth = 0; $null -ne $exception -and $depth -lt 8; $depth++) {
        if ($exception.GetType().FullName -match '(?:^|\.)(AuthenticationRequiredException|MsalUiRequiredException)$') { return $true }
        $exception = Get-Field $exception 'InnerException'
    }
    return $false
}

function Test-GraphSilentAuthenticationRequired {
    param($ErrorRecord)
    $exception = Get-Field $ErrorRecord 'Exception' $ErrorRecord
    for ($depth = 0; $null -ne $exception -and $depth -lt 8; $depth++) {
        if ([string](Get-Field $exception 'Message' '') -match 'OUTLOOK_AUTH_INTERACTION_REQUIRED:') { return $true }
        $exception = Get-Field $exception 'InnerException'
    }
    return $false
}

function Invoke-GraphInteractiveAuthentication {
    if ($script:LongWaitGraphRequireSilent) { throw [Security.Authentication.AuthenticationException]::new('OUTLOOK_AUTH_INTERACTION_REQUIRED: Saved Microsoft sign-in requires renewed interaction; no device code will be issued by this background worker.') }
    $record = Wait-LongWaitGraphAuthentication -Credential $script:LongWaitGraphCredential -RequestContext $script:LongWaitGraphRequest -WaitSeconds 900
    if ($script:LongWaitGraphRememberLogin) {
        Save-GraphAuthenticationRecord -Record $record -Path $script:LongWaitGraphRecordPath
        $script:LongWaitGraphRecordLoaded = $true
        Write-Event 'authentication_record_saved' 'Remembered Microsoft sign-in is enabled. The SDK token cache is encrypted by Windows; the separate record contains account metadata only.' @{ record_path = $script:LongWaitGraphRecordPath; cache_name = 'OutlookLocalArchive.Graph.v1' }
    }
}

function Test-GraphTokenRefreshRequired {
    param($ExpiresOn, [DateTimeOffset]$Now = [DateTimeOffset]::UtcNow)
    if ($null -eq $ExpiresOn) { return $true }
    return ([DateTimeOffset]$ExpiresOn -le $Now.AddMinutes(5))
}

function Update-LongWaitGraphSessionToken {
    param([switch]$Force)
    if ($null -eq $script:LongWaitGraphCredential) { return }
    if (-not $Force -and -not (Test-GraphTokenRefreshRequired $script:LongWaitGraphExpiresOn)) { return }
    try { $tokenResult = Wait-LongWaitGraphToken -Credential $script:LongWaitGraphCredential -RequestContext $script:LongWaitGraphRequest -WaitSeconds 900 }
    catch {
        if (-not (Test-GraphInteractionRequired $_)) { throw }
        Write-Event 'authentication_required' 'Microsoft requires renewed sign-in for this saved account. Existing account policy still applies.'
        Invoke-GraphInteractiveAuthentication
        $tokenResult = Wait-LongWaitGraphToken -Credential $script:LongWaitGraphCredential -RequestContext $script:LongWaitGraphRequest -WaitSeconds 900
    }
    $secureToken = ConvertTo-SecureString -String $tokenResult.Token -AsPlainText -Force
    try {
        # AccessToken's SDK parameter set inherently uses Process context. It
        # does not accept ContextScope or apply Connect's 120-second user flow.
        Connect-MgGraph -AccessToken $secureToken -NoWelcome -ErrorAction Stop | Out-Null
        $script:LongWaitGraphExpiresOn = $tokenResult.ExpiresOn
    } finally {
        $secureToken.Dispose()
        $tokenResult = $null
    }
}

function Connect-GraphAccountLongWait {
    param([hashtable]$Parameters)
    $remember = [bool](Get-Field $Parameters 'RememberLogin' $true)
    $requireSilent = [bool](Get-Field $Parameters 'RequireSilent' $false)
    $created = New-LongWaitGraphCredential -Parameters $Parameters -RememberLogin $remember -RequireSilent:$requireSilent
    $script:LongWaitGraphCredential = $created.Credential
    $script:LongWaitGraphRequest = $created.RequestContext
    $script:LongWaitGraphExpiresOn = $null
    $script:LongWaitGraphRememberLogin = $created.RememberLogin
    $script:LongWaitGraphRecordPath = $created.RecordPath
    $script:LongWaitGraphRecordLoaded = $created.RecordLoaded
    $script:LongWaitGraphRequireSilent = $created.RequireSilent
    if ($requireSilent -and -not $created.RecordLoaded) { throw [Security.Authentication.AuthenticationException]::new('OUTLOOK_AUTH_INTERACTION_REQUIRED: No saved Microsoft account record exists; run auth_setup.ps1 interactively first.') }
    if ($created.RecordLoaded) {
        Write-Event 'authentication_cache' 'Attempting the saved Microsoft account and encrypted SDK cache without a device-code prompt.' @{ remember_login = $remember }
    } else {
        Write-Event 'authentication_wait' 'Microsoft sign-in allows up to 15 minutes. Use the device code below.' @{ wait_seconds = $created.AuthWaitSeconds; remember_login = $remember }
        if ($remember) { Invoke-GraphInteractiveAuthentication }
    }
    Update-LongWaitGraphSessionToken -Force
}
