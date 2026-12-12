#Requires -Version 5.1

[CmdletBinding()]
param(
    [string]$OutputRoot = '',
    [ValidateRange(1, 5)]
    [int]$ReadRetryCount = 4,
    [ValidateRange(1, 3)]
    [int]$WriteAttemptCount = 2,
    [ValidateRange(5, 60)]
    [int]$PermissionVerificationTimeoutSeconds = 20,
    [ValidateRange(1000, 100000)]
    [int]$MessageTraceResultLimit = 20000,
    [string]$PreferredCreationDomain = '',
    [string]$DefaultDistributionGroupOwner = '',
    [string]$ProfilePath = '',
    [switch]$Fresh,
    [switch]$RefreshCache,
    [switch]$BulkPreviewOnly,
    [switch]$QuickLookup
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

if ($ProfilePath -and -not $Fresh) {
    $profileFile = Get-Item -LiteralPath $ProfilePath -ErrorAction Stop
    $settings = Import-PowerShellDataFile -LiteralPath $profileFile.FullName
    foreach ($setting in 'OutputRoot', 'PreferredCreationDomain', 'DefaultDistributionGroupOwner') {
        if ($PSBoundParameters.ContainsKey($setting) -or -not $settings.ContainsKey($setting)) { continue }
        $value = $settings[$setting]
        if ($value -isnot [string]) { throw "Profile setting '$setting' must be a string." }
        if ($setting -eq 'OutputRoot' -and $value -and -not [IO.Path]::IsPathRooted($value)) {
            $value = Join-Path $profileFile.DirectoryName $value
        }
        Set-Variable -Name $setting -Value $value
    }
}

$resolvedScriptRoot = $PSScriptRoot
if ([string]::IsNullOrWhiteSpace($resolvedScriptRoot) -and $MyInvocation.MyCommand.Path) {
    $resolvedScriptRoot = Split-Path -Parent $MyInvocation.MyCommand.Path
}
if ([string]::IsNullOrWhiteSpace($resolvedScriptRoot)) {
    $resolvedScriptRoot = (Get-Location).Path
}
if ([string]::IsNullOrWhiteSpace($OutputRoot)) {
    $OutputRoot = Join-Path $resolvedScriptRoot 'Output'
}

$script:ToolVersion = '1.4.1'
$script:Administrator = 'Unknown'
$script:ConnectionContext = ''
$script:AuditDirectory = Join-Path $OutputRoot 'Audit'
$script:ExportDirectory = Join-Path $OutputRoot 'Exports'
$script:ReadRetryCount = $ReadRetryCount
$script:WriteAttemptCount = $WriteAttemptCount
$script:ToolkitSessionStateSchemaVersion = 1

$script:ToolName = 'M365 Exchange Online Administration'
$script:PreferredCreationDomain = $PreferredCreationDomain
$script:DefaultDistributionGroupOwner = $DefaultDistributionGroupOwner
$script:NestedGroupTraversalLimit = 5000
$script:MaximumDisplayedSearchCandidates = 20
$script:ExchangeSearchCancelled = $false
$script:LastExchangeRecipientSearchText = ''
$script:ExchangeRecipientDirectoryCache = $null
$script:ExchangeRecipientDirectoryLoadedAtUtc = $null
$script:ExchangeRecipientExactIndex = @{}
$script:PrincipalResolutionCache = @{}
$script:ExchangeRecipientCacheSchemaVersion = 2
$script:ExchangeRecipientCacheVariableName = 'M365ExchangeAdminRecipientCacheV300'
$script:ExchangeTenantId = ''
$script:ExchangeRecipientSearchProperties = @(
    'DisplayName',
    'Alias',
    'PrimarySmtpAddress',
    'RecipientTypeDetails',
    'ExternalDirectoryObjectId'
)
$script:ToolkitSessionStateVariableName = 'M365ExchangeAdminSessionStateV300'
$script:ExchangeModuleImportedThisRun = $false
$script:CurrentService = 'Exchange'
$script:PermissionVerificationTimeoutSeconds = $PermissionVerificationTimeoutSeconds
$script:MessageTraceResultLimit = $MessageTraceResultLimit
$script:MessageTracePageSize = 20
$script:MessageTraceBulkDetailLimit = 200
$script:MessageTraceRequestTimes = New-Object System.Collections.ArrayList
$script:MessageTraceWizardCancelled = $false
$script:ReverseDelegationPartialReasons = New-Object System.Collections.ArrayList
$script:AuditPath = Join-Path $script:AuditDirectory ('M365-ExchangeAdmin-Audit-v2-{0}.csv' -f (Get-Date -Format 'yyyyMMdd'))

function Initialize-OutputDirectories {
    foreach ($path in @($OutputRoot, $script:AuditDirectory, $script:ExportDirectory)) {
        if (-not (Test-Path -LiteralPath $path)) {
            New-Item -Path $path -ItemType Directory -Force | Out-Null
        }
    }
}
function Get-ToolkitSessionState {
        $variable = Get-Variable -Name $script:ToolkitSessionStateVariableName -Scope Global -ErrorAction SilentlyContinue
        if ($variable -and $variable.Value -and
            (Get-SafeProperty -InputObject $variable.Value -Name 'SchemaVersion' -DefaultValue 0) -eq $script:ToolkitSessionStateSchemaVersion) {
            return $variable.Value
        }
        $state = [pscustomobject]@{
            SchemaVersion = $script:ToolkitSessionStateSchemaVersion
            ExchangeModuleVersion            = ''
ExchangeCommandsValidatedVersion = ''
        }
        Set-Variable -Name $script:ToolkitSessionStateVariableName -Scope Global -Value $state -Force
        return $state
    }
function Save-ToolkitSessionState {
    param([Parameter(Mandatory = $true)]$State)

    Set-Variable -Name $script:ToolkitSessionStateVariableName -Scope Global -Value $State -Force
}
function New-ToolkitNavigationException {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('ExchangeHome')]
        [string]$Destination
    )
    $exception = New-Object System.OperationCanceledException ("Toolkit navigation: {0}" -f $Destination)
    $exception.Data['M365NavigationDestination'] = $Destination
    return $exception
}
function Invoke-ToolkitNavigation {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('ExchangeHome')]
        [string]$Destination
    )
    throw (New-ToolkitNavigationException -Destination $Destination)
}
function Get-ToolkitNavigationDestination {
    param($ErrorRecord)

    if ($ErrorRecord -and $ErrorRecord.Exception -and
        $ErrorRecord.Exception.Data.Contains('M365NavigationDestination')) {
        return [string]$ErrorRecord.Exception.Data['M365NavigationDestination']
    }
    return ''
}
function Test-ToolkitNavigationException {
    param($ErrorRecord)

    return -not [string]::IsNullOrWhiteSpace((Get-ToolkitNavigationDestination -ErrorRecord $ErrorRecord))
}
function Show-ToolkitNavigationOptions {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('Exchange')]
        [string]$Service,
        [string]$BackLabel = 'Back'
    )
    Write-Host ("[0] {0}" -f $BackLabel)
    Write-Host '[00] Exchange Online administration'
}
function Show-CurrentServiceNavigationOptions {
    param([string]$BackLabel = 'Cancel')
    Show-ToolkitNavigationOptions -Service Exchange -BackLabel $BackLabel
}
function Invoke-CurrentServiceHome {
    Invoke-ToolkitNavigation -Destination ExchangeHome
}
function Get-SafeProperty {
    param(
        [Parameter(Mandatory = $true)][AllowNull()]$InputObject,
        [Parameter(Mandatory = $true)][string]$Name,
        $DefaultValue = $null
    )

    if ($null -eq $InputObject) {
        return $DefaultValue
    }

    $property = $InputObject.PSObject.Properties[$Name]
    if ($null -eq $property) {
        return $DefaultValue
    }

    return $property.Value
}
function ConvertTo-PlainString {
    param($Value)

    if ($null -eq $Value) {
        return ''
    }

    return [string]$Value
}
function ConvertTo-StringList {
    param($Value)

    $items = @($Value | ForEach-Object {
        $text = ConvertTo-PlainString $_
        foreach ($part in @($text -split ',')) {
            $trimmed = $part.Trim().Trim([char[]]'{}')
            if ($trimmed) {
                $trimmed
            }
        }
    })

    return (($items | Select-Object -Unique) -join ', ')
}
function Test-BooleanTrue {
    param($Value)

    if ($Value -is [bool]) {
        return $Value
    }

    return ((ConvertTo-PlainString $Value) -match '^(?i:true|yes|1)$')
}
function Test-AccessRight {
    param(
        $AccessRights,
        [Parameter(Mandatory = $true)][string]$RequiredRight
    )

    foreach ($accessRight in @($AccessRights)) {
        $text = ConvertTo-PlainString $accessRight
        if ($text -eq $RequiredRight -or $text -match ("(?i)(^|[\s,{{]){0}($|[\s,}}])" -f [regex]::Escape($RequiredRight))) {
            return $true
        }
    }

    return $false
}
function ConvertTo-SafeFileName {
    param([Parameter(Mandatory = $true)][string]$Value)

    $invalidCharacters = [System.IO.Path]::GetInvalidFileNameChars()
    $result = $Value
    foreach ($character in $invalidCharacters) {
        $result = $result.Replace([string]$character, '_')
    }

    return $result.Trim()
}
function Get-ExceptionText {
    param([Parameter(Mandatory = $true)]$ErrorRecord)

    if (Test-ToolkitNavigationException -ErrorRecord $ErrorRecord) {
        throw $ErrorRecord
    }

    $messages = New-Object System.Collections.Generic.List[string]
    if ($ErrorRecord.Exception -and $ErrorRecord.Exception.Message) {
        $messages.Add($ErrorRecord.Exception.Message)
    }
    if ($ErrorRecord.ErrorDetails -and $ErrorRecord.ErrorDetails.Message) {
        $messages.Add($ErrorRecord.ErrorDetails.Message)
    }

    return (($messages | Select-Object -Unique) -join ' | ')
}
function Test-TransientError {
    param([Parameter(Mandatory = $true)]$ErrorRecord)

    $text = Get-ExceptionText -ErrorRecord $ErrorRecord
    $transientPattern = '(?i)(429|too many requests|throttl|temporar|timeout|timed out|server busy|service unavailable|bad gateway|gateway timeout|connection.*(closed|reset)|502|503|504)'
    return ($text -match $transientPattern)
}
function Test-NotFoundError {
    param([Parameter(Mandatory = $true)]$ErrorRecord)

    $text = Get-ExceptionText -ErrorRecord $ErrorRecord
    $notFoundPattern = "(?i)(404|not found|couldn't be found|could not be found|cannot find|does not exist|doesn't exist|ManagementObjectNotFoundException|Request_ResourceNotFound)"
    return ($text -match $notFoundPattern)
}
function Test-AmbiguousIdentityError {
    param([Parameter(Mandatory = $true)]$ErrorRecord)

    $text = Get-ExceptionText -ErrorRecord $ErrorRecord
    $ambiguousPattern = '(?i)(matches multiple entries|more than one.*match|ambiguous.*(identity|name|recipient)|not unique)'
    return ($text -match $ambiguousPattern)
}
function Test-CalendarPermissionEntryNotFoundError {
    param([Parameter(Mandatory = $true)]$ErrorRecord)

    if (Test-NotFoundError -ErrorRecord $ErrorRecord) {
        return $true
    }

    $text = Get-ExceptionText -ErrorRecord $ErrorRecord
    $calendarPermissionNotFoundPattern = "(?i)(no existing permission entry found|not in the permission list|does not have permissions? on|doesn't have permissions? on)"
    return ($text -match $calendarPermissionNotFoundPattern)
}
function Test-PermissionQueryNoResultsError {
    param([Parameter(Mandatory = $true)]$ErrorRecord)

    $text = Get-ExceptionText -ErrorRecord $ErrorRecord
    $permissionNotFoundPattern = '(?i)(no permissions? (were )?found for (the )?(user|trustee|security principal)|(?:user|trustee).+has no (mailbox )?permissions?)'
    return ($text -match $permissionNotFoundPattern)
}
function Get-RetryDelaySeconds {
    param(
        [Parameter(Mandatory = $true)]$ErrorRecord,
        [Parameter(Mandatory = $true)][int]$Attempt
    )

    $delay = [Math]::Min(30, [Math]::Pow(2, $Attempt))

    try {
        $response = $ErrorRecord.Exception.Response
        if ($response -and $response.Headers) {
            $retryAfter = $response.Headers['Retry-After']
            $parsedDelay = 0
            if ($retryAfter -and [int]::TryParse([string]$retryAfter, [ref]$parsedDelay)) {
                $delay = [Math]::Min(60, [Math]::Max(1, $parsedDelay))
            }
        }
    }
    catch {
        # Fall back to exponential backoff.
    }

    return [int]$delay
}
function Invoke-ReadWithRetry {
    param(
        [Parameter(Mandatory = $true)][scriptblock]$ScriptBlock,
        [Parameter(Mandatory = $true)][string]$Operation,
        [int]$MaximumAttempts = $script:ReadRetryCount
    )

    for ($attempt = 1; $attempt -le $MaximumAttempts; $attempt++) {
        try {
            return (& $ScriptBlock)
        }
        catch {
            $isTransient = Test-TransientError -ErrorRecord $_
            if (-not $isTransient -or $attempt -ge $MaximumAttempts) {
                throw
            }

            $delay = Get-RetryDelaySeconds -ErrorRecord $_ -Attempt $attempt
            Write-Warning ("{0} failed temporarily. Retrying in {1} second(s) ({2}/{3})." -f $Operation, $delay, $attempt, $MaximumAttempts)
            Start-Sleep -Seconds $delay
        }
    }
}
function Write-AuditRecord {
    param(
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $true)]$Target,
        $Subject,
        [string]$Permission = '',
        [string]$PreviousState = '',
        [string]$RequestedState = '',
        [Parameter(Mandatory = $true)][string]$Result,
        [bool]$Verified = $false,
        [string]$CorrelationId = '',
        [string]$Details = '',
        [string]$ErrorMessage = ''
    )

    Initialize-OutputDirectories

    $record = [pscustomobject][ordered]@{
        TimestampLocal       = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
        TimestampUtc         = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
        ToolVersion          = $script:ToolVersion
        Administrator        = $script:Administrator
        WindowsUser          = $env:USERNAME
        TenantId             = if ($script:ExchangeTenantId) { $script:ExchangeTenantId } else { 'Unknown' }
        TenantEndpoint       = ''
        Action               = $Action
        TargetType           = ConvertTo-PlainString (Get-SafeProperty -InputObject $Target -Name 'Type')
        TargetDisplayName    = ConvertTo-PlainString (Get-SafeProperty -InputObject $Target -Name 'DisplayName')
        TargetIdentity       = ConvertTo-PlainString (Get-SafeProperty -InputObject $Target -Name 'Identity')
        TargetObjectId       = ConvertTo-PlainString (Get-SafeProperty -InputObject $Target -Name 'ObjectId')
        TargetSearchText     = ConvertTo-PlainString (Get-SafeProperty -InputObject $Target -Name 'SearchText')
        SubjectDisplayName   = ConvertTo-PlainString (Get-SafeProperty -InputObject $Subject -Name 'DisplayName')
        SubjectIdentity      = ConvertTo-PlainString (Get-SafeProperty -InputObject $Subject -Name 'Identity')
        SubjectObjectId      = ConvertTo-PlainString (Get-SafeProperty -InputObject $Subject -Name 'ObjectId')
        SubjectType          = ConvertTo-PlainString (Get-SafeProperty -InputObject $Subject -Name 'Type')
        SubjectSearchText    = ConvertTo-PlainString (Get-SafeProperty -InputObject $Subject -Name 'SearchText')
        Permission           = $Permission
        PreviousState        = $PreviousState
        RequestedState       = $RequestedState
        Result               = $Result
        Verified             = $Verified
        CorrelationId        = $CorrelationId
        Details             = $Details
        ErrorMessage         = Protect-EvidenceError $ErrorMessage
    }

    $record | Export-Csv -LiteralPath $script:AuditPath -NoTypeInformation -Append -Encoding UTF8 -ErrorAction Stop
}
function Initialize-ExchangeModule {
    $state = Get-ToolkitSessionState
    $module = Get-Module -Name ExchangeOnlineManagement |
        Sort-Object Version -Descending |
        Select-Object -First 1

    if (-not $module) {
        $availableModule = Get-Module -ListAvailable -Name ExchangeOnlineManagement |
            Sort-Object Version -Descending |
            Select-Object -First 1
        if (-not $availableModule) {
            Write-Host 'ExchangeOnlineManagement is not installed.'
            if (-not (Confirm-Action -Prompt 'Install ExchangeOnlineManagement for the current user and retry startup?' -Default No)) {
                Write-Host 'Installation declined. Exiting without connecting to Exchange Online.'
                return $null
            }
            Install-Module -Name ExchangeOnlineManagement -Scope CurrentUser -ErrorAction Stop | Out-Null
            $availableModule = Get-Module -ListAvailable -Name ExchangeOnlineManagement |
                Sort-Object Version -Descending |
                Select-Object -First 1
            if (-not $availableModule) {
                throw 'ExchangeOnlineManagement is still unavailable after installation. Check the module path and restart Windows PowerShell.'
            }
        }

        Write-Host ("Loading ExchangeOnlineManagement {0}..." -f $availableModule.Version) -ForegroundColor Cyan
        Import-Module -Name $availableModule.Path -Global -ErrorAction Stop
        $script:ExchangeModuleImportedThisRun = $true
        $module = Get-Module -Name ExchangeOnlineManagement |
            Sort-Object Version -Descending |
            Select-Object -First 1
    }
    else {
        Write-Host ("ExchangeOnlineManagement {0} is already loaded." -f $module.Version) -ForegroundColor Green
    }

    if (-not $module) {
        throw 'ExchangeOnlineManagement could not be loaded.'
    }

    $moduleVersion = $module.Version.ToString()
    if ((ConvertTo-PlainString (Get-SafeProperty $state 'ExchangeCommandsValidatedVersion')) -ne $moduleVersion) {
        $requiredCommands = @(
            'Connect-ExchangeOnline',
            'Get-ConnectionInformation',
            'Get-EXORecipient',
            'Get-EXOMailbox'
        )
        $missingCommands = @(Get-Command -Name $requiredCommands -ErrorAction SilentlyContinue |
            ForEach-Object { $_.Name })
        $missingCommands = @($requiredCommands | Where-Object { $missingCommands -notcontains $_ })
        if ($missingCommands.Count -gt 0) {
            throw ("ExchangeOnlineManagement does not provide required command(s): {0}. Update the module in a new PowerShell window." -f ($missingCommands -join ', '))
        }
        $state.ExchangeCommandsValidatedVersion = $moduleVersion
    }

    $state.ExchangeModuleVersion = $moduleVersion
    Save-ToolkitSessionState -State $state
    return $module
}
function Connect-ExchangeService {

    $script:ExchangeTenantId = ''
    $exchangeConnected = $false
    $connection = $null
    try {
        $connection = Get-ConnectionInformation -ErrorAction Stop | Where-Object {
            $isEopSession = Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsEopSession' -DefaultValue $false)
            -not $isEopSession
        } | Select-Object -First 1
    }
    catch {
        $connection = $null
    }

    if ($connection) {
        $connectedUser = ConvertTo-PlainString (Get-SafeProperty -InputObject $connection -Name 'UserPrincipalName')
        if (-not [string]::IsNullOrWhiteSpace($connectedUser)) {
            $script:Administrator = $connectedUser
        }

        Write-Host ("Validating existing Exchange Online connection for {0}..." -f $script:Administrator) -ForegroundColor Cyan
    }

    # Get-ConnectionInformation can occasionally stop returning useful metadata
    # before the imported Exchange cmdlet context has lost its ability to renew
    # authentication. Always try one real read before starting a new connection.
    if (Get-Command -Name Get-EXORecipient -ErrorAction SilentlyContinue) {
        try {
            # A real REST request allows the Exchange Online module to renew its
            # cached access token. TokenStatus metadata alone can be stale after
            # the original access token reaches its normal expiry time.
            Invoke-ReadWithRetry -Operation 'Existing Exchange Online connection validation' -MaximumAttempts 2 -ScriptBlock {
                Get-EXORecipient -ResultSize 1 -ErrorAction Stop | Select-Object -First 1 | Out-Null
            }
            $exchangeConnected = $true

            # Re-read the connection so the displayed account and token metadata
            # reflect any silent renewal performed by the validation request.
            try {
                $refreshedConnection = Get-ConnectionInformation -ErrorAction Stop | Where-Object {
                    $isEopSession = Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsEopSession' -DefaultValue $false)
                    -not $isEopSession
                } | Select-Object -First 1
                $refreshedUser = ConvertTo-PlainString (Get-SafeProperty -InputObject $refreshedConnection -Name 'UserPrincipalName')
                if (-not [string]::IsNullOrWhiteSpace($refreshedUser)) {
                    $script:Administrator = $refreshedUser
                }
            }
            catch {
                # The Exchange request already proved the connection is usable.
            }

            Write-Host ("Reusing existing Exchange Online connection for {0}." -f $script:Administrator) -ForegroundColor Green
        }
        catch {
            if (Test-TransientError -ErrorRecord $_) {
                throw ("The existing Exchange Online connection could not be validated because of a temporary service or network error. Authentication was not restarted. Details: {0}" -f (Get-ExceptionText $_))
            }

            if ($connection) {
                Write-Host 'The existing Exchange Online connection could not execute a read request. Reconnecting...' -ForegroundColor Yellow
            }
        }
    }

    if (-not $exchangeConnected) {
        if (-not $connection) {
            Write-Host 'Connecting to Exchange Online...' -ForegroundColor Cyan
        }

        $connectParameters = @{
            ShowBanner  = $false
            ErrorAction = 'Stop'
        }
        if ($connection) {
            $connectedUser = ConvertTo-PlainString (Get-SafeProperty -InputObject $connection -Name 'UserPrincipalName')
            if (-not [string]::IsNullOrWhiteSpace($connectedUser)) {
                $connectParameters['UserPrincipalName'] = $connectedUser
            }
        }

        Connect-ExchangeOnline @connectParameters
        try {
            $connection = Get-ConnectionInformation -ErrorAction Stop | Where-Object {
                $isEopSession = Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsEopSession' -DefaultValue $false)
                -not $isEopSession
            } | Select-Object -First 1
            $connectedUser = ConvertTo-PlainString (Get-SafeProperty -InputObject $connection -Name 'UserPrincipalName')
            if (-not [string]::IsNullOrWhiteSpace($connectedUser)) {
                $script:Administrator = $connectedUser
            }
        }
        catch {
            # Connection metadata may be unavailable.
        }
    }

    $script:Administrator = 'Unknown'
    try {
        $currentConnections = @(Get-ConnectionInformation -ErrorAction Stop | Where-Object {
            $isEopSession = Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsEopSession' -DefaultValue $false)
            $prefix = ConvertTo-PlainString (Get-SafeProperty $_ 'ModulePrefix')
            -not $isEopSession -and -not $prefix
        })
        # Do not attribute writes to an arbitrary account if more than one
        # unprefixed connection remains in the PowerShell window.
        $currentConnection = if ($currentConnections.Count -eq 1) { $currentConnections[0] }
        $connectedUser = ConvertTo-PlainString (Get-SafeProperty -InputObject $currentConnection -Name 'UserPrincipalName')
        $connectedTenantId = ConvertTo-PlainString (Get-SafeProperty -InputObject $currentConnection -Name 'TenantID')
        if (-not [string]::IsNullOrWhiteSpace($connectedUser)) {
            $script:Administrator = $connectedUser
        }
        if (-not [string]::IsNullOrWhiteSpace($connectedTenantId)) {
            $script:ExchangeTenantId = $connectedTenantId
        }
    }
    catch {
        # The real Exchange read already validated the session. Account metadata
        # is helpful for cache isolation but is not required for Exchange access.
    }

    $tenantLabel = if ($script:ExchangeTenantId) { $script:ExchangeTenantId } else { 'Unknown' }
    $script:ConnectionContext = "Exchange Online | Tenant: $tenantLabel | Microsoft 365 account: $script:Administrator"
    Write-Host $script:ConnectionContext -ForegroundColor Green
}
function ConvertTo-TargetFromExchangeRecipient {
    param([Parameter(Mandatory = $true)]$Recipient, [hashtable]$GroupAuthorityCache, [switch]$ReadOnly)

    $recipientType = [string](Get-SafeProperty -InputObject $Recipient -Name 'RecipientTypeDetails')
    $supportedTypes = @(
        'UserMailbox',
        'SharedMailbox',
        'MailUniversalDistributionGroup',
        'MailUniversalSecurityGroup',
        'MailUser',
        'MailContact'
    )
    $supported = $supportedTypes -contains $recipientType
    $readOnlyReason = ''

    switch ($recipientType) {
        'DynamicDistributionGroup' {
            $readOnlyReason = 'Dynamic distribution-group membership is calculated and cannot be changed manually.'
        }
        'GroupMailbox' {
            $readOnlyReason = 'Microsoft 365 group management requires Microsoft Graph for this toolkit. Graph-dependent features are not supported under the current security requirements; manage this group manually in Microsoft 365 or Microsoft Entra admin center.'
        }
        'GuestMailUser' {
            $readOnlyReason = 'Guest mail users are represented by Microsoft Entra B2B objects. This Exchange-only toolkit does not modify them; manage the guest manually in the Microsoft Entra admin center.'
        }
        default {
            if (-not $supported) {
                $readOnlyReason = "Recipient type '$recipientType' is outside the supported Exchange management scope."
            }
        }
    }

    $primarySmtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'PrimarySmtpAddress')
    $identity = $primarySmtpAddress
    if (-not $identity) {
        $identity = ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'ExternalDirectoryObjectId')
    }

    $target = [pscustomobject]@{
        Type               = $recipientType
        Backend            = 'Exchange'
        DisplayName        = ConvertTo-PlainString (Get-SafeProperty $Recipient 'DisplayName')
        Identity           = $identity
        PrimarySmtpAddress = $primarySmtpAddress
        Alias              = ConvertTo-PlainString (Get-SafeProperty $Recipient 'Alias')
        ObjectId           = ConvertTo-PlainString (Get-SafeProperty $Recipient 'ExternalDirectoryObjectId')
        SearchText         = ''
        Supported          = $supported
        ReadOnlyReason     = $readOnlyReason
        Raw                = $Recipient
    }

    if (-not $ReadOnly -and $supported -and $recipientType -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup')) {
        try {
            $distributionGroup = Get-ExchangeGroupAuthority -Target $target -Cache $GroupAuthorityCache
            if (Test-BooleanTrue (Get-SafeProperty $distributionGroup 'IsDirSynced')) {
                $target.Supported = $false
                $target.ReadOnlyReason = 'This group is synchronized from on-premises Active Directory and must be changed at its source.'
            }
        }
        catch {
            # Do not hide an authorization, connection, or service error during
            # the source-of-authority safety check.
            throw
        }
    }

    return $target
}
function Get-ExchangeGroupAuthority {
    param($Target, [hashtable]$Cache)
    $key = Get-BulkRecipientKey $Target
    if ($null -eq $Cache -or -not $Cache.ContainsKey($key)) {
        try {
            $groups = @(Invoke-ReadWithRetry -Operation 'Check Exchange group source of authority' -ScriptBlock {
                Get-DistributionGroup -Identity $Target.Identity -ErrorAction Stop
            } | Where-Object { $null -ne $_ })
            if ($groups.Count -ne 1 -or $null -eq (Get-SafeProperty $groups[0] 'IsDirSynced')) {
                throw 'The live group source of authority could not be determined.'
            }
            $liveId = ConvertTo-PlainString (Get-SafeProperty $groups[0] 'ExternalDirectoryObjectId')
            if ($Target.ObjectId -and $liveId -and $Target.ObjectId -ine $liveId) { throw 'The selected group identity has changed.' }
            $entry = @{ Group = $groups[0]; Error = $null }
        }
        catch {
            if (Test-ToolkitNavigationException $_) { throw }
            $entry = @{ Group = $null; Error = $_ }
        }
        if ($null -ne $Cache) { $Cache[$key] = $entry }
    }
    else { $entry = $Cache[$key] }
    if ($entry.Error) { throw $entry.Error }
    return $entry.Group
}
function Assert-ExchangeGroupWritable {
    param($Target)
    if (Test-BooleanTrue (Get-SafeProperty (Get-ExchangeGroupAuthority $Target) 'IsDirSynced')) {
        throw 'This group is synchronized from on-premises and must be changed at its source.'
    }
}
function Get-ExchangeRecipientSearchKey {
    param([Parameter(Mandatory = $true)]$Recipient)

    $objectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'ExternalDirectoryObjectId')
    if ($objectId) {
        return 'id:' + $objectId.ToLowerInvariant()
    }

    $smtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'PrimarySmtpAddress')
    if ($smtpAddress) {
        return 'smtp:' + $smtpAddress.ToLowerInvariant()
    }

    $alias = ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'Alias')
    $displayName = ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'DisplayName')
    return ('fallback:{0}|{1}' -f $alias, $displayName).ToLowerInvariant()
}
function Get-ExchangeRecipientExactIndexKeys {
    param([Parameter(Mandatory = $true)]$Recipient)

    $keys = New-Object System.Collections.Generic.List[string]
    foreach ($propertyName in @('DisplayName', 'Alias', 'PrimarySmtpAddress', 'ExternalDirectoryObjectId')) {
        $value = (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name $propertyName)).Trim()
        if ($value) {
            $normalized = $value.ToLowerInvariant()
            if (-not $keys.Contains($normalized)) {
                $keys.Add($normalized)
            }
        }
    }
    return @($keys.ToArray())
}
function Initialize-ExchangeRecipientLookupIndexes {
    $script:ExchangeRecipientExactIndex = @{}
    $script:PrincipalResolutionCache = @{}

    foreach ($recipient in @($script:ExchangeRecipientDirectoryCache)) {
        foreach ($key in @(Get-ExchangeRecipientExactIndexKeys -Recipient $recipient)) {
            if (-not $script:ExchangeRecipientExactIndex.ContainsKey($key)) {
                $script:ExchangeRecipientExactIndex[$key] = New-Object System.Collections.ArrayList
            }
            [void]$script:ExchangeRecipientExactIndex[$key].Add($recipient)
        }
    }
}
function Get-ExchangeRecipientDirectoryExactMatches {
    param([Parameter(Mandatory = $true)][string]$SearchText)

    if ($null -eq $script:ExchangeRecipientDirectoryCache) {
        return @()
    }
    if ($null -eq $script:ExchangeRecipientExactIndex -or $script:ExchangeRecipientExactIndex.Count -eq 0) {
        Initialize-ExchangeRecipientLookupIndexes
    }

    $key = $SearchText.Trim().ToLowerInvariant()
    if (-not $key -or -not $script:ExchangeRecipientExactIndex.ContainsKey($key)) {
        return @()
    }
    return @($script:ExchangeRecipientExactIndex[$key])
}
function Get-ExactExchangeRecipient {
    param([Parameter(Mandatory = $true)][string]$Identity, [switch]$Live, [switch]$ThrowIfAmbiguous)

    $cachedMatches = @(if (-not $Live) { Get-ExchangeRecipientDirectoryExactMatches -SearchText $Identity })
    if ($cachedMatches.Count -eq 1) {
        return $cachedMatches[0]
    }
    if ($cachedMatches.Count -gt 1) {
        return $null
    }

    if ([string]::IsNullOrWhiteSpace($Identity)) { return $null }
    $results = @()
    try {
        $results = @(Invoke-ReadWithRetry -Operation 'Resolve exact Exchange recipient' -ScriptBlock {
            Get-EXORecipient -Identity $Identity -Properties $script:ExchangeRecipientSearchProperties -ErrorAction Stop
        } | Where-Object { $null -ne $_ })
    }
    catch {
        if ((Test-NotFoundError -ErrorRecord $_) -or (-not $ThrowIfAmbiguous -and (Test-AmbiguousIdentityError -ErrorRecord $_))) {
            return $null
        }
        throw
    }

    # Get-EXORecipient can behave like an unfiltered query for some non-unique
    # or unresolved Identity values. Never treat a collection as one recipient.
    if ($results.Count -ne 1) {
        if ($ThrowIfAmbiguous -and $results.Count -gt 1) { throw 'The exact lookup returned multiple recipients; review the identity.' }
        return $null
    }

    $recipient = $results[0]
    $type = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'RecipientTypeDetails')
    $displayName = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'DisplayName')
    $smtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')
    $objectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'ExternalDirectoryObjectId')
    if (-not $type -or (-not $displayName -and -not $smtpAddress -and -not $objectId)) {
        return $null
    }

    return $recipient
}
function Get-ExchangeRecipientCachePropertySignature {
    return ($script:ExchangeRecipientSearchProperties -join '|')
}
function Save-ExchangeRecipientDirectoryCache {
    if ($null -eq $script:ExchangeRecipientDirectoryCache) {
        return
    }

    $loadedAtUtc = $script:ExchangeRecipientDirectoryLoadedAtUtc
    if ($null -eq $loadedAtUtc) {
        $loadedAtUtc = [datetime]::UtcNow
        $script:ExchangeRecipientDirectoryLoadedAtUtc = $loadedAtUtc
    }

    $persistentCache = [pscustomobject]@{
        SchemaVersion      = $script:ExchangeRecipientCacheSchemaVersion
        TenantId           = $script:ExchangeTenantId
        Administrator      = $script:Administrator
        LoadedAtUtc        = $loadedAtUtc.ToString('o', [Globalization.CultureInfo]::InvariantCulture)
        PropertySignature  = Get-ExchangeRecipientCachePropertySignature
        Recipients         = @($script:ExchangeRecipientDirectoryCache)
    }
    Set-Variable -Name $script:ExchangeRecipientCacheVariableName -Scope Global -Value $persistentCache -Force
}
function Set-ExchangeRecipientDirectoryCacheSnapshot {
    param([Parameter(Mandatory = $true)]$Cache)

    $invalidReason = Get-ExchangeRecipientDirectoryCacheInvalidReason -Cache $Cache
    if ($invalidReason) {
        throw ("The new Exchange recipient directory cannot be activated because {0}." -f $invalidReason)
    }

    $script:ExchangeRecipientDirectoryCache = @(
        Get-SafeProperty -InputObject $Cache -Name 'Recipients' -DefaultValue @()
    )
    $script:ExchangeRecipientDirectoryLoadedAtUtc = ConvertFrom-ExchangeRecipientCacheTimestamp -Cache $Cache
    Initialize-ExchangeRecipientLookupIndexes
    Set-Variable -Name $script:ExchangeRecipientCacheVariableName -Scope Global -Value $Cache -Force
}
function Clear-ExchangeRecipientDirectoryCache {
    $script:ExchangeRecipientDirectoryCache = $null
    $script:ExchangeRecipientDirectoryLoadedAtUtc = $null
    $script:ExchangeRecipientExactIndex = @{}
    $script:PrincipalResolutionCache = @{}
    Remove-Variable -Name $script:ExchangeRecipientCacheVariableName -Scope Global -Force -ErrorAction SilentlyContinue
}
function Get-PersistentExchangeRecipientDirectoryCache {
    if ($Fresh -or $RefreshCache -or -not (Test-ToolkitGuid $script:ExchangeTenantId) -or $script:Administrator -eq 'Unknown') { return $null }
    $cacheVariable = Get-Variable -Name $script:ExchangeRecipientCacheVariableName -Scope Global -ErrorAction SilentlyContinue
    if ($null -eq $cacheVariable) {
        return $null
    }
    return $cacheVariable.Value
}
function ConvertFrom-ExchangeRecipientCacheTimestamp {
    param([Parameter(Mandatory = $true)]$Cache)

    $schemaVersionText = ConvertTo-PlainString (Get-SafeProperty -InputObject $Cache -Name 'SchemaVersion')
    $schemaVersion = 0
    if (-not [int]::TryParse($schemaVersionText, [ref]$schemaVersion)) {
        return $null
    }

    if ($schemaVersion -eq 2) {
        $loadedAtUtcText = ConvertTo-PlainString (Get-SafeProperty -InputObject $Cache -Name 'LoadedAtUtc')
        $loadedAtUtc = [datetime]::MinValue
        $parsed = [datetime]::TryParseExact(
            $loadedAtUtcText,
            'o',
            [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::RoundtripKind,
            [ref]$loadedAtUtc
        )
        if (-not $parsed) {
            return $null
        }
        if ($loadedAtUtc.Kind -eq [DateTimeKind]::Unspecified) {
            return [DateTime]::SpecifyKind($loadedAtUtc, [DateTimeKind]::Utc)
        }
        return $loadedAtUtc.ToUniversalTime()
    }

    if ($schemaVersion -eq 1) {
        # v1.9.0 kept a real DateTime object in the same PowerShell process.
        # Read the object directly instead of converting it through a
        # culture-dependent string. This also migrates that cache to schema 2.
        $legacyValue = Get-SafeProperty -InputObject $Cache -Name 'LoadedAtLocal'
        if ($legacyValue -isnot [datetime]) {
            return $null
        }
        $legacyDate = [datetime]$legacyValue
        if ($legacyDate.Kind -eq [DateTimeKind]::Utc) {
            return $legacyDate
        }
        if ($legacyDate.Kind -eq [DateTimeKind]::Unspecified) {
            $legacyDate = [DateTime]::SpecifyKind($legacyDate, [DateTimeKind]::Local)
        }
        return $legacyDate.ToUniversalTime()
    }

    return $null
}
function Get-ExchangeRecipientDirectoryCacheInvalidReason {
    param([Parameter(Mandatory = $true)]$Cache)

    $schemaVersionText = ConvertTo-PlainString (Get-SafeProperty -InputObject $Cache -Name 'SchemaVersion')
    $schemaVersion = 0
    if (-not [int]::TryParse($schemaVersionText, [ref]$schemaVersion) -or $schemaVersion -notin @(1, $script:ExchangeRecipientCacheSchemaVersion)) {
        return 'its cache format is not compatible with this script version'
    }

    $cachedSignature = ConvertTo-PlainString (Get-SafeProperty -InputObject $Cache -Name 'PropertySignature')
    if ($cachedSignature -ne (Get-ExchangeRecipientCachePropertySignature)) {
        return 'its searchable-property set does not match this script version'
    }

    $cachedTenantId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Cache -Name 'TenantId')
    if ($script:ExchangeTenantId) {
        if (-not $cachedTenantId) {
            return 'it does not contain the current Exchange Online tenant identity'
        }
        if ($cachedTenantId -ine $script:ExchangeTenantId) {
            return 'it belongs to a different Exchange Online tenant'
        }
    }

    $cachedAdministrator = ConvertTo-PlainString (Get-SafeProperty -InputObject $Cache -Name 'Administrator')
    $currentAdministratorIsExchangeIdentity = $script:Administrator -and $script:Administrator.Contains('@')
    if ($currentAdministratorIsExchangeIdentity) {
        if (-not $cachedAdministrator) {
            return 'it does not contain the current administrator identity'
        }
        if ($cachedAdministrator -ine $script:Administrator) {
            return 'it was loaded using a different administrator account'
        }
    }

    $recipients = @(Get-SafeProperty -InputObject $Cache -Name 'Recipients' -DefaultValue @())
    if ($recipients.Count -eq 0) {
        return 'it contains no recipient records'
    }
    $sampleType = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipients[0] -Name 'RecipientTypeDetails')
    if (-not $sampleType) {
        return 'its recipient records do not have the expected Exchange properties'
    }

    $loadedAtUtc = ConvertFrom-ExchangeRecipientCacheTimestamp -Cache $Cache
    if ($null -eq $loadedAtUtc) {
        return 'it does not contain a valid load timestamp'
    }

    return ''
}
function New-ExchangeRecipientDirectoryCacheSnapshot {
    Write-Host ''
    Write-Host 'Preparing recipient search...' -ForegroundColor Cyan
    Write-Host 'Loading all mail-enabled Exchange recipients into memory. This makes name, alias, and email searches faster and more accurate.' -ForegroundColor Gray
    $recipients = @(Invoke-ReadWithRetry -Operation 'Load searchable Exchange recipient directory' -ScriptBlock {
        Get-EXORecipient -ResultSize Unlimited -Properties $script:ExchangeRecipientSearchProperties -ErrorAction Stop
    } | Where-Object { $null -ne $_ })
    if (@($recipients | Where-Object { -not (Get-SafeProperty $_ 'RecipientTypeDetails') }).Count) {
        throw 'The directory returned an incomplete recipient projection. No cache was saved.'
    }

    $snapshot = [pscustomobject]@{
        SchemaVersion     = $script:ExchangeRecipientCacheSchemaVersion
        TenantId          = $script:ExchangeTenantId
        Administrator     = $script:Administrator
        LoadedAtUtc       = [datetime]::UtcNow.ToString('o', [Globalization.CultureInfo]::InvariantCulture)
        PropertySignature = Get-ExchangeRecipientCachePropertySignature
        Recipients        = @($recipients)
    }
    $invalidReason = Get-ExchangeRecipientDirectoryCacheInvalidReason -Cache $snapshot
    if ($invalidReason) {
        throw ("The newly loaded Exchange recipient directory failed validation because {0}." -f $invalidReason)
    }
    return $snapshot
}
function Reload-ExchangeRecipientDirectory {
    $snapshot = New-ExchangeRecipientDirectoryCacheSnapshot
    Set-ExchangeRecipientDirectoryCacheSnapshot -Cache $snapshot
    Write-Host ("Recipient search is ready. Loaded {0:N0} mail-enabled recipients." -f @($script:ExchangeRecipientDirectoryCache).Count) -ForegroundColor Green
    Write-Host 'This directory will remain cached while this PowerShell window stays open.' -ForegroundColor Gray
    return @($script:ExchangeRecipientDirectoryCache)
}
function Get-ExchangeRecipientDirectory {
    if ($null -eq $script:ExchangeRecipientDirectoryCache) {
        if ($QuickLookup) {
            if (-not (Confirm-Action -Prompt 'This action needs the Exchange recipient directory. Load it now?' -Default No) -or
                -not (Initialize-StandaloneExchangeDirectory)) { throw 'Directory search cancelled; exact SMTP and GUID lookup are still available.' }
        }
        else { Reload-ExchangeRecipientDirectory | Out-Null }
    }

    return @($script:ExchangeRecipientDirectoryCache)
}
function Update-ExchangeRecipientDirectoryCache {
    param([Parameter(Mandatory = $true)]$Recipient)

    if ($null -eq $script:ExchangeRecipientDirectoryCache) {
        return
    }

    $recipientKey = Get-ExchangeRecipientSearchKey -Recipient $Recipient
    $script:ExchangeRecipientDirectoryCache = @(
        @($script:ExchangeRecipientDirectoryCache | Where-Object {
            (Get-ExchangeRecipientSearchKey -Recipient $_) -ne $recipientKey
        })
        $Recipient
    )
    Initialize-ExchangeRecipientLookupIndexes
    Save-ExchangeRecipientDirectoryCache
}
function Test-ExchangeRecipientSearchMatch {
    param(
        [Parameter(Mandatory = $true)]$Recipient,
        [Parameter(Mandatory = $true)][string]$SearchText
    )

    $search = $SearchText.Trim().ToLowerInvariant()
    if (-not $search) {
        return $false
    }

    $fields = @(
        (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'DisplayName')).ToLowerInvariant(),
        (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'Alias')).ToLowerInvariant(),
        (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'PrimarySmtpAddress')).ToLowerInvariant(),
        (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'ExternalDirectoryObjectId')).ToLowerInvariant()
    )

    foreach ($field in $fields) {
        if ($field -and $field.IndexOf($search, [System.StringComparison]::Ordinal) -ge 0) {
            return $true
        }
    }

    $terms = @($search -split '\s+' | Where-Object { $_ })
    if ($terms.Count -eq 0) {
        return $false
    }

    foreach ($term in $terms) {
        $termMatched = $false
        foreach ($field in $fields) {
            if ($field -and $field.IndexOf($term, [System.StringComparison]::Ordinal) -ge 0) {
                $termMatched = $true
                break
            }
        }
        if (-not $termMatched) {
            return $false
        }
    }

    return $true
}
function Get-ExchangeRecipientSearchScore {
    param(
        [Parameter(Mandatory = $true)]$Recipient,
        [Parameter(Mandatory = $true)][string]$SearchText
    )

    $search = $SearchText.Trim().ToLowerInvariant()
    $objectId = (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'ExternalDirectoryObjectId')).ToLowerInvariant()
    $smtpAddress = (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'PrimarySmtpAddress')).ToLowerInvariant()
    $alias = (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'Alias')).ToLowerInvariant()
    $displayName = (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'DisplayName')).ToLowerInvariant()

    if ($objectId -eq $search) { return 0 }
    if ($smtpAddress -eq $search) { return 1 }
    if ($alias -eq $search) { return 2 }
    if ($displayName -eq $search) { return 3 }
    if ($smtpAddress.StartsWith($search) -or $alias.StartsWith($search)) { return 10 }
    if ($displayName.StartsWith($search)) { return 20 }

    $displayWords = @($displayName -split '[\s,._-]+' | Where-Object { $_ })
    if (@($displayWords | Where-Object { $_.StartsWith($search) }).Count -gt 0) { return 30 }

    $smtpIndex = $smtpAddress.IndexOf($search)
    $aliasIndex = $alias.IndexOf($search)
    $displayIndex = $displayName.IndexOf($search)
    if ($smtpIndex -ge 0) { return 40 + $smtpIndex }
    if ($aliasIndex -ge 0) { return 50 + $aliasIndex }
    if ($displayIndex -ge 0) { return 60 + $displayIndex }

    $terms = @($search -split '\s+' | Where-Object { $_ })
    $displayTermScore = 0
    $allTermsInDisplayName = $terms.Count -gt 0
    foreach ($term in $terms) {
        $termIndex = $displayName.IndexOf($term)
        if ($termIndex -lt 0) {
            $allTermsInDisplayName = $false
            break
        }
        $displayTermScore += $termIndex
    }
    if ($allTermsInDisplayName) { return 100 + $displayTermScore }

    return 500 + [Math]::Abs($displayName.Length - $search.Length)
}
function Select-ExchangeRecipientSearchCandidate {
    param(
        [Parameter(Mandatory = $true)][object[]]$Candidates,
        [Parameter(Mandatory = $true)][string]$SearchText,
        [string[]]$AllowedRecipientTypes = @(),
        [string]$OperationLabel = 'this operation'
    )

    if ($Candidates.Count -eq 1) {
        return $Candidates[0]
    }

    $displayCount = [Math]::Min($Candidates.Count, $script:MaximumDisplayedSearchCandidates)
    $displayCandidates = @($Candidates | Select-Object -First $displayCount)
    [Array]::Reverse($displayCandidates)
    Write-Host ''
    Write-Host ("Multiple recipients found for '{0}'" -f $SearchText) -ForegroundColor Yellow
    Write-Host ''
    for ($index = 0; $index -lt $displayCount; $index++) {
        $candidate = $displayCandidates[$index]
        $displayNumber = $displayCount - $index
        Write-Host ("[{0}] {1}" -f $displayNumber, (ConvertTo-PlainString (Get-SafeProperty -InputObject $candidate -Name 'DisplayName'))) -ForegroundColor Cyan
        Write-Host ("    Email : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $candidate -Name 'PrimarySmtpAddress')))
        Write-Host ("    Alias : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $candidate -Name 'Alias')))
        Write-Host ("    Type  : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $candidate -Name 'RecipientTypeDetails')))
        Write-Host ''
    }

    if ($Candidates.Count -gt $displayCount) {
        Write-Host ("Showing the best {0} of {1} matches, ordered from broader to closest." -f $displayCount, $Candidates.Count) -ForegroundColor Yellow
    }
    else {
        Write-Host 'Matches are ordered from broader to closest.' -ForegroundColor Yellow
    }
    Write-Host 'The closest match is listed last and numbered [1].'
    Write-Host 'Enter R to refine the search.'
    Show-CurrentServiceNavigationOptions

    while ($true) {
        $selection = (Read-Host 'Select recipient').Trim()
        if ($selection -eq '0') {
            $script:ExchangeSearchCancelled = $true
            return $null
        }
        if ($selection -eq '00') { Invoke-CurrentServiceHome }
        if ($selection -ieq 'R') {
            $refinedSearch = Read-Host 'Refine search'
            if ([string]::IsNullOrWhiteSpace($refinedSearch)) {
                Write-Warning 'Enter search text or select one of the displayed recipients.'
                continue
            }
            return Resolve-ExchangeRecipientSearch -SearchText $refinedSearch.Trim() -AllowedRecipientTypes $AllowedRecipientTypes -OperationLabel $OperationLabel
        }

        $selectionNumber = 0
        if ([int]::TryParse($selection, [ref]$selectionNumber) -and $selectionNumber -ge 1 -and $selectionNumber -le $displayCount) {
            return $displayCandidates[$displayCount - $selectionNumber]
        }
        Write-Warning ("Enter 0, R, or a number from 1 through {0}." -f $displayCount)
    }
}
function Resolve-ExchangeRecipientSearch {
    param(
        [Parameter(Mandatory = $true)][string]$SearchText,
        [string[]]$AllowedRecipientTypes = @(),
        [string]$OperationLabel = 'this operation'
    )

    $script:ExchangeSearchCancelled = $false
    $search = $SearchText.Trim()
    $script:LastExchangeRecipientSearchText = $search
    if (-not $search) {
        return $null
    }

    $isGuid = $search -match '^[0-9a-fA-F]{8}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{4}-[0-9a-fA-F]{12}$'
    $exactRecipient = $null
    if ($search.Contains('@') -or $isGuid) {
        $exactRecipient = Get-ExactExchangeRecipient -Identity $search -Live:$QuickLookup
    }

    if ($exactRecipient) {
        $exactType = ConvertTo-PlainString (Get-SafeProperty -InputObject $exactRecipient -Name 'RecipientTypeDetails')
        if ($AllowedRecipientTypes.Count -gt 0 -and $exactType -notin $AllowedRecipientTypes) {
            throw ("'{0}' resolved as '{1}', which is not valid for {2}." -f $search, $exactType, $OperationLabel)
        }
        return $exactRecipient
    }

    if ($QuickLookup -and ($search.Contains('@') -or $isGuid)) {
        Write-Warning 'No unique exact Exchange recipient was returned. Enter a name or alias to explicitly search the directory.'
        return $null
    }
    $directory = @(Get-ExchangeRecipientDirectory)
    $directoryExactMatches = @(Get-ExchangeRecipientDirectoryExactMatches -SearchText $search)
    if ($directoryExactMatches.Count -eq 1) {
        $exactRecipient = $directoryExactMatches[0]
        $exactType = ConvertTo-PlainString (Get-SafeProperty -InputObject $exactRecipient -Name 'RecipientTypeDetails')
        if ($AllowedRecipientTypes.Count -gt 0 -and $exactType -notin $AllowedRecipientTypes) {
            throw ("'{0}' resolved as '{1}', which is not valid for {2}." -f $search, $exactType, $OperationLabel)
        }
        return $exactRecipient
    }

    $matchedCandidates = @($directory | Where-Object {
        $candidateType = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'RecipientTypeDetails')
        ($AllowedRecipientTypes.Count -eq 0 -or $candidateType -in $AllowedRecipientTypes) -and
        (Test-ExchangeRecipientSearchMatch -Recipient $_ -SearchText $search)
    })

    $candidateMap = @{}
    foreach ($candidate in $matchedCandidates) {
        $candidateMap[(Get-ExchangeRecipientSearchKey -Recipient $candidate)] = $candidate
    }

    $rankedCandidates = @($candidateMap.Values | ForEach-Object {
        [pscustomobject]@{
            Recipient = $_
            Score     = Get-ExchangeRecipientSearchScore -Recipient $_ -SearchText $search
        }
    } | Sort-Object Score, @{ Expression = {
        ConvertTo-PlainString (Get-SafeProperty -InputObject $_.Recipient -Name 'DisplayName')
    } } | ForEach-Object { $_.Recipient })

    if ($rankedCandidates.Count -eq 0) {
        return $null
    }

    return Select-ExchangeRecipientSearchCandidate -Candidates $rankedCandidates -SearchText $search -AllowedRecipientTypes $AllowedRecipientTypes -OperationLabel $OperationLabel
}
function Resolve-ExchangeTargetObject {
    param(
        [Parameter(Mandatory = $true)][string]$Identity,
        [switch]$ExactOnly
    )

    if ($ExactOnly) {
        $exchangeRecipient = Get-ExactExchangeRecipient -Identity $Identity
    }
    else {
        $exchangeRecipient = Resolve-ExchangeRecipientSearch -SearchText $Identity -OperationLabel 'existing-object management'
    }

    if ($exchangeRecipient) {
        $target = ConvertTo-TargetFromExchangeRecipient -Recipient $exchangeRecipient
        $target.SearchText = if ($ExactOnly) { $Identity } else { $script:LastExchangeRecipientSearchText }
        return $target
    }

    return $null
}
function Resolve-ExchangeUser {
    param([Parameter(Mandatory = $true)][string]$Identity)

    $allowedTypes = @('UserMailbox', 'MailUser', 'GuestMailUser', 'RemoteUserMailbox')
    $recipient = Resolve-ExchangeRecipientSearch -SearchText $Identity -AllowedRecipientTypes $allowedTypes -OperationLabel 'mailbox permissions, calendar permissions, or group ownership'
    if (-not $recipient) {
        if ($script:ExchangeSearchCancelled) { return $null }
        throw "No eligible Exchange user was found for '$Identity'."
    }

    $type = [string](Get-SafeProperty $recipient 'RecipientTypeDetails')
    $smtpAddress = ConvertTo-PlainString (Get-SafeProperty $recipient 'PrimarySmtpAddress')
    return [pscustomobject]@{
        DisplayName = ConvertTo-PlainString (Get-SafeProperty $recipient 'DisplayName')
        Identity    = $smtpAddress
        ObjectId    = ConvertTo-PlainString (Get-SafeProperty $recipient 'ExternalDirectoryObjectId')
        Type        = $type
        SearchText  = $script:LastExchangeRecipientSearchText
        Raw         = $recipient
    }
}
function Test-StaticMailEnabledGroupType {
    param([string]$RecipientType)

    return ($RecipientType -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup'))
}
function Resolve-ExchangeGroupMember {
    param([Parameter(Mandatory = $true)][string]$Identity)

    $allowedUserTypes = @('UserMailbox', 'MailUser', 'GuestMailUser', 'RemoteUserMailbox')
    $allowedGroupTypes = @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup')
    $allowedTypes = @($allowedUserTypes + $allowedGroupTypes)
    $recipient = Resolve-ExchangeRecipientSearch -SearchText $Identity -AllowedRecipientTypes $allowedTypes -OperationLabel 'Exchange group membership'
    if (-not $recipient) {
        if ($script:ExchangeSearchCancelled) { return $null }
        throw "No supported mail-enabled Exchange recipient was found for '$Identity'."
    }

    $type = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'RecipientTypeDetails')
    $smtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')
    if (-not $smtpAddress) {
        throw "'$Identity' resolved without a usable primary SMTP address."
    }

    return [pscustomobject]@{
        DisplayName = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'DisplayName')
        Identity    = $smtpAddress
        ObjectId    = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'ExternalDirectoryObjectId')
        Type        = $type
        SearchText  = $script:LastExchangeRecipientSearchText
        Raw         = $recipient
    }
}
function Test-ExchangeRecipientMatch {
    param(
        [Parameter(Mandatory = $true)]$Left,
        [Parameter(Mandatory = $true)]$Right
    )

    $leftObjectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Left -Name 'ObjectId')
    $rightObjectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Right -Name 'ObjectId')
    if ($leftObjectId -and $rightObjectId) {
        return ($leftObjectId -ieq $rightObjectId)
    }

    $leftIdentity = ConvertTo-PlainString (Get-SafeProperty -InputObject $Left -Name 'Identity')
    $rightIdentity = ConvertTo-PlainString (Get-SafeProperty -InputObject $Right -Name 'Identity')
    return ($leftIdentity -and $rightIdentity -and $leftIdentity -ieq $rightIdentity)
}
function Get-ExchangeRecipientTraversalKey {
    param([Parameter(Mandatory = $true)]$Recipient)

    $objectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'ObjectId')
    if ($objectId) {
        return 'id:' + $objectId.ToLowerInvariant()
    }

    $identity = ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'Identity')
    if ($identity) {
        return 'identity:' + $identity.ToLowerInvariant()
    }

    throw 'A nested group was returned without a usable object ID or email address.'
}
function Test-ExchangeNestedGroupContainsRecipient {
    param(
        [Parameter(Mandatory = $true)]$RootGroup,
        [Parameter(Mandatory = $true)]$Recipient
    )

    $queue = New-Object System.Collections.Queue
    $queue.Enqueue($RootGroup)
    $visited = @{}
    $groupsInspected = 0

    while ($queue.Count -gt 0) {
        $group = $queue.Dequeue()
        $groupKey = Get-ExchangeRecipientTraversalKey -Recipient $group
        if ($visited.ContainsKey($groupKey)) {
            continue
        }
        $visited[$groupKey] = $true

        $groupsInspected++
        if ($groupsInspected -gt $script:NestedGroupTraversalLimit) {
            throw ("Nested-group validation exceeded the safety limit of {0} groups." -f $script:NestedGroupTraversalLimit)
        }

        $groupIdentity = ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'Identity')
        if (-not $groupIdentity) {
            throw 'A nested group could not be inspected because its identity is empty.'
        }

        $members = Invoke-ReadWithRetry -Operation ("Inspect nested members of {0}" -f $groupIdentity) -ScriptBlock {
            @(Get-DistributionGroupMember -Identity $groupIdentity -ResultSize Unlimited -ErrorAction Stop)
        }

        foreach ($member in $members) {
            $memberIdentity = ConvertTo-PlainString (Get-SafeProperty -InputObject $member -Name 'PrimarySmtpAddress')
            $memberObjectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $member -Name 'ExternalDirectoryObjectId')
            if (-not $memberIdentity) {
                $memberIdentity = $memberObjectId
            }

            $memberRecord = [pscustomobject]@{
                DisplayName = ConvertTo-PlainString (Get-SafeProperty -InputObject $member -Name 'DisplayName')
                Identity    = $memberIdentity
                ObjectId    = $memberObjectId
                Type        = ConvertTo-PlainString (Get-SafeProperty -InputObject $member -Name 'RecipientTypeDetails')
            }

            if (Test-ExchangeRecipientMatch -Left $memberRecord -Right $Recipient) {
                return $true
            }

            if (Test-StaticMailEnabledGroupType -RecipientType $memberRecord.Type) {
                $queue.Enqueue($memberRecord)
            }
        }
    }

    return $false
}
function Resolve-PrincipalSummary {
    param([Parameter(Mandatory = $true)]$Identity)

    $identityText = (ConvertTo-PlainString $Identity).Trim()
    $cacheKey = $identityText.ToLowerInvariant()
    if ($cacheKey -and $script:PrincipalResolutionCache.ContainsKey($cacheKey)) {
        return $script:PrincipalResolutionCache[$cacheKey]
    }

    # Permission entries can retain orphaned Windows security identifiers after
    # the original principal is removed or can no longer be resolved. Exchange
    # may return a server-style error for these values, which previously caused
    # the generic transient-read handler to wait and retry four times per SID.
    # A SID is not a valid Exchange recipient identity for enrichment, so keep
    # it visible in the report without making a remote recipient lookup.
    if ($identityText -match '^S-\d-\d+(?:-\d+)+$') {
        $summary = [pscustomobject]@{
            Key                    = $cacheKey
            DisplayName            = $identityText
            Identity               = $identityText
            ObjectId               = ''
            RecipientTypeDetails   = 'UnresolvedPrincipal'
        }
        if ($cacheKey) { $script:PrincipalResolutionCache[$cacheKey] = $summary }
        return $summary
    }

    try {
        $recipient = Get-ExactExchangeRecipient -Identity $identityText
        if (-not $recipient) {
            throw "No exact Exchange recipient was found for '$identityText'."
        }
        $smtpAddress = ConvertTo-PlainString (Get-SafeProperty $recipient 'PrimarySmtpAddress')
        $objectId = ConvertTo-PlainString (Get-SafeProperty $recipient 'ExternalDirectoryObjectId')
        $key = $objectId
        if (-not $key) { $key = $smtpAddress }
        if (-not $key) { $key = $identityText }

        $summary = [pscustomobject]@{
            Key                    = $key.ToLowerInvariant()
            DisplayName            = ConvertTo-PlainString (Get-SafeProperty $recipient 'DisplayName')
            Identity               = $smtpAddress
            ObjectId               = $objectId
            RecipientTypeDetails   = ConvertTo-PlainString (Get-SafeProperty $recipient 'RecipientTypeDetails')
        }
        if ($cacheKey) { $script:PrincipalResolutionCache[$cacheKey] = $summary }
        foreach ($resolvedKey in @($smtpAddress, $objectId)) {
            if ($resolvedKey) {
                $script:PrincipalResolutionCache[$resolvedKey.ToLowerInvariant()] = $summary
            }
        }
        return $summary
    }
    catch {
        $summary = [pscustomobject]@{
            Key                    = $cacheKey
            DisplayName            = $identityText
            Identity               = $identityText
            ObjectId               = ''
            RecipientTypeDetails   = 'UnresolvedPrincipal'
        }
        if ($cacheKey) { $script:PrincipalResolutionCache[$cacheKey] = $summary }
        return $summary
    }
}
function Get-ExchangeGroupMembers {
    param([Parameter(Mandatory = $true)]$Target)

    $members = Invoke-ReadWithRetry -Operation 'Read Exchange group members' -ScriptBlock {
        @(Get-DistributionGroupMember -Identity $Target.Identity -ResultSize Unlimited -ErrorAction Stop)
    }

    $rows = @($members | ForEach-Object {
        if ($null -eq $_) { return }
        [pscustomobject]@{
            DisplayName          = ConvertTo-PlainString (Get-SafeProperty $_ 'DisplayName')
            Identity             = ConvertTo-PlainString (Get-SafeProperty $_ 'PrimarySmtpAddress')
            ObjectId             = ConvertTo-PlainString (Get-SafeProperty $_ 'ExternalDirectoryObjectId')
            RecipientTypeDetails = ConvertTo-PlainString (Get-SafeProperty $_ 'RecipientTypeDetails')
            AssignmentType       = 'Member'
            FullAccess           = $null
            SendAs               = $null
            SendOnBehalf         = $null
            Backend              = 'Exchange'
        }
    })

    # Sorting is applied after normalization so both distribution groups and
    # mail-enabled security groups have the same predictable display order.
    return @($rows | Sort-Object DisplayName, Identity)
}
function Get-ExchangeGroupOwners {
    param([Parameter(Mandatory = $true)]$Target, [switch]$LivePrincipals, [hashtable]$LiveCache = @{})

    $groups = @(Invoke-ReadWithRetry -Operation 'Read Exchange group owners' -ScriptBlock {
        Get-DistributionGroup -Identity $Target.Identity -ErrorAction Stop
    } | Where-Object { $null -ne $_ })
    if ($groups.Count -ne 1 -or -not $groups[0].PSObject.Properties['ManagedBy']) {
        throw 'The group did not expose a usable owner collection.'
    }
    $group = $groups[0]

    $owners = @()
    foreach ($ownerEntry in @($group.ManagedBy | Where-Object { $null -ne $_ })) {
        $principal = if ($LivePrincipals) {
            $reference = ConvertTo-PlainString (Get-SafeProperty $ownerEntry 'DistinguishedName')
            if (-not $reference) { $reference = ConvertTo-PlainString $ownerEntry }
            (Resolve-ExchangeBatchIdentity $reference '' $LiveCache).Target
        }
        else { Resolve-PrincipalSummary -Identity $ownerEntry }
        $owners += [pscustomobject]@{
            DisplayName          = $principal.DisplayName
            Identity             = $principal.Identity
            ObjectId             = $principal.ObjectId
            RecipientTypeDetails = if ($LivePrincipals) { $principal.Type } else { $principal.RecipientTypeDetails }
            AssignmentType       = 'Owner'
            FullAccess           = $null
            SendAs               = $null
            SendOnBehalf         = $null
            Backend              = 'Exchange'
        }
    }

    return @($owners | Sort-Object DisplayName, Identity)
}
function Get-ExchangeGroupAssignments {
    param([Parameter(Mandatory = $true)]$Target)

    $assignments = @()
    $assignments += @(Get-ExchangeGroupMembers -Target $Target)
    $assignments += @(Get-ExchangeGroupOwners -Target $Target)
    return $assignments
}
function Get-FullAccessPermissionEntries {
    param([Parameter(Mandatory = $true)]$Target)

    return Invoke-ReadWithRetry -Operation 'Read Full Access permissions' -ScriptBlock {
        if (Get-Command Get-EXOMailboxPermission -ErrorAction SilentlyContinue) {
            $permissionEntries = @(Get-EXOMailboxPermission -Identity $Target.Identity -ResultSize Unlimited -ErrorAction Stop)
        }
        else {
            $permissionEntries = @(Get-MailboxPermission -Identity $Target.Identity -ErrorAction Stop)
        }

        @($permissionEntries | Where-Object {
            $isInherited = Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsInherited' -DefaultValue $false)
            $isDeny = Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'Deny' -DefaultValue $false)
            $hasFullAccess = Test-AccessRight -AccessRights (Get-SafeProperty -InputObject $_ -Name 'AccessRights' -DefaultValue @()) -RequiredRight 'FullAccess'
            $principalText = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'User')

            -not $isInherited -and -not $isDeny -and $hasFullAccess -and $principalText -notmatch '(?i)(NT AUTHORITY\\SELF|^SELF$|S-1-5-10)'
        })
    }
}
function Get-SharedMailboxDelegates {
    param([Parameter(Mandatory = $true)]$Target)

    $delegates = @{}

    $fullAccessEntries = @(Get-FullAccessPermissionEntries -Target $Target)

    foreach ($entry in $fullAccessEntries) {
        $principal = Resolve-PrincipalSummary -Identity $entry.User
        if (-not $delegates.ContainsKey($principal.Key)) {
            $delegates[$principal.Key] = [pscustomobject]@{
                DisplayName          = $principal.DisplayName
                Identity             = $principal.Identity
                ObjectId             = $principal.ObjectId
                RecipientTypeDetails = $principal.RecipientTypeDetails
                FullAccess           = $false
                SendAs               = $false
                SendOnBehalf         = $false
                Backend              = 'Exchange'
            }
        }
        $delegates[$principal.Key].FullAccess = $true
    }

    $sendAsEntries = Invoke-ReadWithRetry -Operation 'Read Send As permissions' -ScriptBlock {
        if (Get-Command Get-EXORecipientPermission -ErrorAction SilentlyContinue) {
            $permissionEntries = @(Get-EXORecipientPermission -Identity $Target.Identity -AccessRights SendAs -ResultSize Unlimited -ErrorAction Stop)
        }
        else {
            $permissionEntries = @(Get-RecipientPermission -Identity $Target.Identity -ErrorAction Stop)
        }
        @($permissionEntries | Where-Object {
            $isInherited = Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsInherited' -DefaultValue $false)
            $hasSendAs = Test-AccessRight -AccessRights (Get-SafeProperty -InputObject $_ -Name 'AccessRights' -DefaultValue @()) -RequiredRight 'SendAs'
            $trusteeText = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'Trustee')

            -not $isInherited -and $hasSendAs -and $trusteeText -notmatch '(?i)(NT AUTHORITY\\SELF|^SELF$|S-1-5-10)'
        })
    }

    foreach ($entry in $sendAsEntries) {
        $principal = Resolve-PrincipalSummary -Identity $entry.Trustee
        if (-not $delegates.ContainsKey($principal.Key)) {
            $delegates[$principal.Key] = [pscustomobject]@{
                DisplayName          = $principal.DisplayName
                Identity             = $principal.Identity
                ObjectId             = $principal.ObjectId
                RecipientTypeDetails = $principal.RecipientTypeDetails
                FullAccess           = $false
                SendAs               = $false
                SendOnBehalf         = $false
                Backend              = 'Exchange'
            }
        }
        $delegates[$principal.Key].SendAs = $true
    }

    $mailbox = Invoke-ReadWithRetry -Operation 'Read Send on Behalf permissions' -ScriptBlock {
        Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
    }

    foreach ($entry in @(Get-SafeProperty -InputObject $mailbox -Name 'GrantSendOnBehalfTo' -DefaultValue @())) {
        $principal = Resolve-PrincipalSummary -Identity $entry
        if (-not $delegates.ContainsKey($principal.Key)) {
            $delegates[$principal.Key] = [pscustomobject]@{
                DisplayName          = $principal.DisplayName
                Identity             = $principal.Identity
                ObjectId             = $principal.ObjectId
                RecipientTypeDetails = $principal.RecipientTypeDetails
                FullAccess           = $false
                SendAs               = $false
                SendOnBehalf         = $false
                Backend              = 'Exchange'
            }
        }
        $delegates[$principal.Key].SendOnBehalf = $true
    }

    return @($delegates.Values | Sort-Object DisplayName)
}
function Get-PrimaryCalendarFolder {
    param([Parameter(Mandatory = $true)]$Target)

    $folders = Invoke-ReadWithRetry -Operation 'Discover primary calendar folder' -ScriptBlock {
        if (Get-Command Get-EXOMailboxFolderStatistics -ErrorAction SilentlyContinue) {
            @(Get-EXOMailboxFolderStatistics -Identity $Target.Identity -FolderScope Calendar -ErrorAction Stop)
        }
        else {
            @(Get-MailboxFolderStatistics -Identity $Target.Identity -FolderScope Calendar -ErrorAction Stop)
        }
    }

    $calendar = @($folders | Where-Object {
        (ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'FolderType')) -eq 'Calendar'
    } | Select-Object -First 1)

    if ($calendar.Count -eq 0) {
        throw "The primary calendar folder could not be discovered for '$($Target.Identity)'."
    }

    $folderPath = ConvertTo-PlainString (Get-SafeProperty -InputObject $calendar[0] -Name 'FolderPath')
    if (-not $folderPath) {
        $folderName = ConvertTo-PlainString (Get-SafeProperty -InputObject $calendar[0] -Name 'Name')
        if (-not $folderName) {
            throw "Exchange returned the primary calendar without a usable folder path for '$($Target.Identity)'."
        }
        $folderPath = '/' + $folderName
    }

    $folderPath = $folderPath.Replace('/', '\')
    if (-not $folderPath.StartsWith('\')) {
        $folderPath = '\' + $folderPath
    }

    return [pscustomobject]@{
        Name       = ConvertTo-PlainString (Get-SafeProperty -InputObject $calendar[0] -Name 'Name')
        FolderPath = $folderPath
        Identity   = $Target.Identity + ':' + $folderPath
    }
}
function Get-CalendarPermissionPrincipalIdentity {
    param([Parameter(Mandatory = $true)]$PermissionEntry)

    $userValue = Get-SafeProperty -InputObject $PermissionEntry -Name 'User'
    $directSmtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $userValue -Name 'PrimarySmtpAddress')
    if ($directSmtpAddress) {
        return $directSmtpAddress
    }

    $directObjectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $userValue -Name 'ExternalDirectoryObjectId')
    if ($directObjectId) {
        return $directObjectId
    }

    $adRecipient = Get-SafeProperty -InputObject $userValue -Name 'ADRecipient'
    if ($adRecipient) {
        $smtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $adRecipient -Name 'PrimarySmtpAddress')
        if ($smtpAddress) {
            return $smtpAddress
        }

        $externalObjectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $adRecipient -Name 'ExternalDirectoryObjectId')
        if ($externalObjectId) {
            return $externalObjectId
        }
    }

    $displayName = ConvertTo-PlainString (Get-SafeProperty -InputObject $userValue -Name 'DisplayName')
    if ($displayName) {
        return $displayName
    }

    $identityText = ConvertTo-PlainString $userValue
    if ($identityText) {
        return $identityText
    }

    return 'Unresolved calendar principal'
}
function Get-CalendarPermissionEntries {
    param(
        [Parameter(Mandatory = $true)]$Target,
        $CalendarFolder,
        [switch]$IncludeDefaultPrincipals
    )

    if (-not $CalendarFolder) {
        $CalendarFolder = Get-PrimaryCalendarFolder -Target $Target
    }

    $permissionEntries = Invoke-ReadWithRetry -Operation 'Read primary calendar permissions' -ScriptBlock {
        @(Get-MailboxFolderPermission -Identity $CalendarFolder.Identity -ResultSize Unlimited -ErrorAction Stop)
    }

    $results = @()
    foreach ($entry in $permissionEntries) {
        if ($null -eq $entry) { continue }
        $principalIdentity = Get-CalendarPermissionPrincipalIdentity -PermissionEntry $entry
        $userType = ConvertTo-PlainString (Get-SafeProperty -InputObject (Get-SafeProperty -InputObject $entry -Name 'User') -Name 'UserType')
        $isDefault = $principalIdentity -match '^(?i:Default|Anonymous)$' -or $userType -match '^(?i:Default|Anonymous)$'
        if ($isDefault -and -not $IncludeDefaultPrincipals) { continue }
        $principal = if ($isDefault) {
            [pscustomobject]@{ Key = $principalIdentity; DisplayName = $principalIdentity; Identity = $principalIdentity; ObjectId = ''; RecipientTypeDetails = 'CalendarDefault' }
        }
        else { Resolve-PrincipalSummary -Identity $principalIdentity }
        $accessRights = ConvertTo-StringList (Get-SafeProperty -InputObject $entry -Name 'AccessRights' -DefaultValue @())
        $sharingFlags = ConvertTo-StringList (Get-SafeProperty -InputObject $entry -Name 'SharingPermissionFlags' -DefaultValue @())
        if (-not $sharingFlags) {
            $sharingFlags = 'None'
        }

        $results += [pscustomobject]@{
            Key                    = $principal.Key
            DisplayName            = $principal.DisplayName
            Identity               = $principal.Identity
            ObjectId               = $principal.ObjectId
            RecipientTypeDetails   = $principal.RecipientTypeDetails
            CalendarAccessRights   = $accessRights
            SharingPermissionFlags = $sharingFlags
            CalendarFolderIdentity = $CalendarFolder.Identity
            Backend                = 'Exchange'
        }
    }

    return @($results | Sort-Object DisplayName)
}
function Get-UserMailboxAssignments {
    param([Parameter(Mandatory = $true)]$Target)

    $assignments = @{}
    foreach ($delegate in @(Get-SharedMailboxDelegates -Target $Target)) {
        $keySource = if ($delegate.ObjectId) { $delegate.ObjectId } elseif ($delegate.Identity) { $delegate.Identity } else { $delegate.DisplayName }
        $key = $keySource.ToLowerInvariant()
        $assignments[$key] = [pscustomobject]@{
            Key                    = $key
            DisplayName            = $delegate.DisplayName
            Identity               = $delegate.Identity
            ObjectId               = $delegate.ObjectId
            RecipientTypeDetails   = $delegate.RecipientTypeDetails
            AssignmentType         = 'Mailbox'
            FullAccess             = $delegate.FullAccess
            SendAs                 = $delegate.SendAs
            SendOnBehalf           = $delegate.SendOnBehalf
            CalendarAccessRights   = ''
            SharingPermissionFlags = ''
            CalendarFolderIdentity = ''
            Backend                = 'Exchange'
        }
    }

    foreach ($calendarPermission in @(Get-CalendarPermissionEntries -Target $Target)) {
        $key = $calendarPermission.Key
        if (-not $assignments.ContainsKey($key)) {
            $assignments[$key] = [pscustomobject]@{
                Key                    = $key
                DisplayName            = $calendarPermission.DisplayName
                Identity               = $calendarPermission.Identity
                ObjectId               = $calendarPermission.ObjectId
                RecipientTypeDetails   = $calendarPermission.RecipientTypeDetails
                AssignmentType         = 'Calendar'
                FullAccess             = $false
                SendAs                 = $false
                SendOnBehalf           = $false
                CalendarAccessRights   = $calendarPermission.CalendarAccessRights
                SharingPermissionFlags = $calendarPermission.SharingPermissionFlags
                CalendarFolderIdentity = $calendarPermission.CalendarFolderIdentity
                Backend                = 'Exchange'
            }
        }
        else {
            $assignments[$key].AssignmentType = 'Mailbox, Calendar'
            $assignments[$key].CalendarAccessRights = $calendarPermission.CalendarAccessRights
            $assignments[$key].SharingPermissionFlags = $calendarPermission.SharingPermissionFlags
            $assignments[$key].CalendarFolderIdentity = $calendarPermission.CalendarFolderIdentity
        }
    }

    return @($assignments.Values | Sort-Object DisplayName)
}
function Get-TargetAssignments {
    param([Parameter(Mandatory = $true)]$Target)

    switch ($Target.Type) {
        'UserMailbox' { return @(Get-UserMailboxAssignments -Target $Target) }
        'SharedMailbox' { return @(Get-SharedMailboxDelegates -Target $Target) }
        'MailUniversalDistributionGroup' { return @(Get-ExchangeGroupAssignments -Target $Target) }
        'MailUniversalSecurityGroup' { return @(Get-ExchangeGroupAssignments -Target $Target) }
        default { throw "Unsupported target type '$($Target.Type)'." }
    }
}
function Test-AssignmentState {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [string]$Permission = 'Member'
    )

    if ($Target.Type -in @('UserMailbox', 'SharedMailbox') -and
        $Permission -in @('FullAccess', 'SendAs', 'SendOnBehalf')) {
        $mailboxStates = Get-TargetedMailboxPermissionStates -Target $Target -Subject $Subject -Permissions @($Permission)
        return [bool]$mailboxStates[$Permission]
    }
    elseif ($Target.Type -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup')) {
        if ($Permission -eq 'Owner') {
            $assignments = @(Get-ExchangeGroupOwners -Target $Target)
        }
        elseif ($Permission -eq 'Member') {
            $assignments = @(Get-ExchangeGroupMembers -Target $Target)
        }
        else {
            $assignments = @(Get-TargetAssignments -Target $Target)
        }
    }
    else {
        $assignments = @(Get-TargetAssignments -Target $Target)
    }
    foreach ($assignment in $assignments) {
        if ($null -eq $assignment) { continue }
        if (Test-ExchangeRecipientMatch -Left $Subject -Right $assignment) {
            switch ($Permission) {
                'FullAccess' { return ($assignment.FullAccess -eq $true) }
                'SendAs' { return ($assignment.SendAs -eq $true) }
                'SendOnBehalf' { return ($assignment.SendOnBehalf -eq $true) }
                default { return $true }
            }
        }
    }

    return $false
}
function New-ExchangeChangeOutcome {
    param([string]$Step, $Previous, $Requested, $Observed, $WriteAccepted, [string]$Result, [string]$Reason = '')
    return [pscustomobject][ordered]@{
        Step = $Step; Previous = $Previous; Requested = $Requested; Observed = $Observed; WriteAccepted = $WriteAccepted
        Verified = $Result -in @('NoChange','Success','SuccessAfterVerification'); Result = $Result
        Reason = $Reason; CorrelationId = [guid]::NewGuid().ToString(); ObservedAtUtc = [datetime]::UtcNow
    }
}
function Publish-ExchangeChangeOutcome {
    param($Target,$Subject,[string]$Action,$Outcome,[string]$Details,[switch]$DeferAudit)
    if ($Outcome.Verified) { Write-Host ("{0}: {1} ({2} observed)." -f $Outcome.Step,$Outcome.Result,$Outcome.Observed) -ForegroundColor Green }
    else { Write-Warning ("{0}: {1}: {2}" -f $Outcome.Step,$Outcome.Result,$Outcome.Reason) }
    if (-not $DeferAudit) {
        try {
            Write-AuditRecord -Action $Action -Target $Target -Subject $Subject -Permission $Outcome.Step -PreviousState $Outcome.Previous `
                -RequestedState $Outcome.Requested -Result $Outcome.Result -Verified $Outcome.Verified -CorrelationId $Outcome.CorrelationId `
                -Details $Details -ErrorMessage (Protect-EvidenceError $Outcome.Reason)
        }
        catch { Write-Warning ('Audit append failed; the tenant outcome is unchanged: ' + (Protect-EvidenceError (Get-ExceptionText $_))) }
    }
    return $Outcome
}
function Test-ExchangeWriteRejection {
    param([string]$Reason)
    return ($Reason -match '(?i)\b(?:HTTP(?:/\d(?:\.\d)?)?\s+|status(?: code)?\s*[:=]?\s*|^\s*)(400|401|403|404|409|429)\b|access (?:is )?denied|unauthorized|invalid (?:parameter|argument)|too many requests|rejected')
}
function Get-ExchangeChangeAggregate {
    param([AllowEmptyCollection()][object[]]$Steps)
    $verified = @($Steps | Where-Object Verified -eq $true).Count
    $results = @($Steps | ForEach-Object { $_.Result })
    $status = if (-not $Steps.Count) { 'NotAttempted' }
        elseif ($verified -eq $Steps.Count) { if (@($results | Where-Object { $_ -ne 'NoChange' }).Count) { 'Success' } else { 'NoChange' } }
        elseif ('Failed' -in $results) { if ($verified) { 'Partial' } else { 'Failed' } }
        elseif ('VerificationFailed' -in $results) { 'VerificationFailed' }
        elseif ('PendingPropagation' -in $results) { 'PendingPropagation' }
        elseif ('Cancelled' -in $results) { 'Cancelled' }
        else { 'NotAttempted' }
    return [pscustomobject]@{ Result = $status; Verified = $Steps.Count -gt 0 -and $verified -eq $Steps.Count }
}
function Invoke-VerifiedChange {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $true)][string]$Permission,
        [Parameter(Mandatory = $true)][bool]$DesiredPresent,
        [Parameter(Mandatory = $true)][scriptblock]$ChangeScript,
        [string]$Details = '',
        [switch]$DeferAudit
    )

    $desiredState = if ($DesiredPresent) { 'Present' } else { 'Absent' }
    $read = { if (Test-AssignmentState -Target $Target -Subject $Subject -Permission $Permission) { 'Present' } else { 'Absent' } }
    $previousState = $null
    $observed = $null
    $accepted = $null
    $status = 'Failed'
    $reason = ''
    try {
        $previousState = & $read
        $observed = $previousState
    }
    catch {
        $accepted = $false
        $reason = 'Pre-write state unavailable: ' + (Get-ExceptionText $_)
    }

    if ($previousState -eq $desiredState) { $status = 'NoChange' }
    elseif ($null -ne $previousState) {
        for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
            if ($attempt -gt 1) {
                try {
                    $observed = & $read
                    if ($observed -eq $desiredState) { $status = 'SuccessAfterVerification'; $accepted = $null; break }
                }
                catch { $reason += '; pre-retry read failed: ' + (Get-ExceptionText $_); break }
            }
            try { & $ChangeScript | Out-Null; $accepted = $true }
            catch {
                $writeError = $_
                $reason = Get-ExceptionText $writeError
                $rejected = Test-ExchangeWriteRejection $reason
                $accepted = if ($rejected) { $false }
                $status = if ($rejected) { 'Failed' } else { 'VerificationFailed' }
                Start-Sleep -Seconds 2
                try {
                    $observed = & $read
                    if ($observed -eq $desiredState) { $status = 'SuccessAfterVerification'; $accepted = $null; break }
                }
                catch { $observed = $null; $reason += '; read after write error failed: ' + (Get-ExceptionText $_); break }
                if (-not $rejected -or -not (Test-TransientError $writeError)) { break }
                continue
            }
            foreach ($delay in @(2,4,8)) {
                Start-Sleep -Seconds $delay
                try {
                    $observed = & $read
                    if ($observed -eq $desiredState) { $status = 'Success'; $reason = ''; break }
                    $status = 'PendingPropagation'
                    $reason = 'Write accepted; the requested state was not observed within the verification window. Recheck only.'
                }
                catch {
                    $observed = $null; $status = 'VerificationFailed'; $reason = 'Write accepted; read-back failed: ' + (Get-ExceptionText $_)
                    if (-not (Test-TransientError $_)) { break }
                }
            }
            break
        }
    }
    $outcome = New-ExchangeChangeOutcome $Permission $previousState $desiredState $observed $accepted $status $reason
    return (Publish-ExchangeChangeOutcome $Target $Subject $Action $outcome $Details -DeferAudit:$DeferAudit)
}
function Set-ExchangeGroupMemberSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [Parameter(Mandatory = $true)][bool]$Present,
        [switch]$DeferAudit
    )

    Assert-ExchangeGroupWritable -Target $Target
    $action = if ($Present) { 'AddMember' } else { 'RemoveMember' }
    $requestedState = if ($Present) { 'Present' } else { 'Absent' }
    $isNestedGroup = Test-StaticMailEnabledGroupType -RecipientType $Subject.Type

    if (Test-ExchangeRecipientMatch -Left $Target -Right $Subject) {
        $message = 'A group cannot be added to or removed from itself as a member.'
        if (-not $DeferAudit) { Write-AuditRecord -Action $action -Target $Target -Subject $Subject -Permission 'Member' -PreviousState 'Absent' -RequestedState $requestedState -Result 'Blocked' -Details $message }
        throw $message
    }

    if ($Present -and $isNestedGroup) {
        $wouldCreateCycle = $false
        try {
            $currentSubject = Resolve-ExchangeGroupMember -Identity $Subject.Identity
            if (-not (Test-ExchangeRecipientMatch -Left $currentSubject -Right $Subject)) {
                throw 'The nested group identity changed after it was selected. Resolve the member again.'
            }
            $wouldCreateCycle = Test-ExchangeNestedGroupContainsRecipient -RootGroup $currentSubject -Recipient $Target
        }
        catch {
            $message = Get-ExceptionText -ErrorRecord $_
            if (-not $DeferAudit) { Write-AuditRecord -Action $action -Target $Target -Subject $Subject -Permission 'Member' -RequestedState 'Present' -Result 'PreCheckFailed' -Details 'NestedGroup=True; CycleValidation=Failed' -ErrorMessage $message }
            throw
        }

        if ($wouldCreateCycle) {
            $message = ("Adding {0} to {1} would create a circular nested-group relationship." -f $Subject.Identity, $Target.Identity)
            if (-not $DeferAudit) { Write-AuditRecord -Action $action -Target $Target -Subject $Subject -Permission 'Member' -PreviousState 'Absent' -RequestedState 'Present' -Result 'Blocked' -Details $message }
            throw $message
        }
    }

    $change = if ($Present) {
        { Add-DistributionGroupMember -Identity $Target.Identity -Member $Subject.Identity -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop }
    }
    else {
        { Remove-DistributionGroupMember -Identity $Target.Identity -Member $Subject.Identity -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop }
    }

    $details = if ($isNestedGroup) { 'NestedGroup=True; MemberType=' + $Subject.Type } else { 'NestedGroup=False; MemberType=' + $Subject.Type }
    Invoke-VerifiedChange -Target $Target -Subject $Subject -Action $action -Permission 'Member' -DesiredPresent $Present -ChangeScript $change -Details $details -DeferAudit:$DeferAudit
}
function Set-ExchangeGroupOwnerSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [Parameter(Mandatory = $true)][bool]$Present,
        [switch]$DeferAudit
    )

    Assert-ExchangeGroupWritable -Target $Target
    if (-not $Present) {
        try {
            $currentOwners = @(Get-ExchangeGroupOwners -Target $Target)
        }
        catch {
            $message = Get-ExceptionText -ErrorRecord $_
            if (-not $DeferAudit) { Write-AuditRecord -Action 'RemoveOwner' -Target $Target -Subject $Subject -Permission 'Owner' -RequestedState 'Absent' -Result 'PreCheckFailed' -ErrorMessage $message }
            throw
        }
        $subjectIsOwner = $false
        foreach ($owner in $currentOwners) {
            if (Test-ExchangeRecipientMatch $Subject $owner) {
                $subjectIsOwner = $true
                break
            }
        }

        if ($subjectIsOwner -and $currentOwners.Count -le 1) {
            $message = 'The final group owner cannot be removed. Add another owner first.'
            if (-not $DeferAudit) { Write-AuditRecord -Action 'RemoveOwner' -Target $Target -Subject $Subject -Permission 'Owner' -PreviousState 'Present' -RequestedState 'Absent' -Result 'Blocked' -Details $message }
            throw $message
        }
    }

    $action = if ($Present) { 'AddOwner' } else { 'RemoveOwner' }
    $change = if ($Present) {
        {
            $ownerUpdate = @{ Add = $Subject.Identity }
            Set-DistributionGroup -Identity $Target.Identity -ManagedBy $ownerUpdate -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop
        }
    }
    else {
        {
            $ownerUpdate = @{ Remove = $Subject.Identity }
            Set-DistributionGroup -Identity $Target.Identity -ManagedBy $ownerUpdate -BypassSecurityGroupManagerCheck -Confirm:$false -ErrorAction Stop
        }
    }

    Invoke-VerifiedChange -Target $Target -Subject $Subject -Action $action -Permission 'Owner' -DesiredPresent $Present -ChangeScript $change -DeferAudit:$DeferAudit
}
function Get-MailboxPermissionSubjectIdentityKeys {
    param([Parameter(Mandatory = $true)]$Subject)

    $keys = @{}
    $values = @(
        (Get-SafeProperty -InputObject $Subject -Name 'Identity'),
        (Get-SafeProperty -InputObject $Subject -Name 'ObjectId'),
        (Get-SafeProperty -InputObject $Subject -Name 'DisplayName')
    )

    $raw = Get-SafeProperty -InputObject $Subject -Name 'Raw'
    if ($raw) {
        foreach ($propertyName in @(
            'PrimarySmtpAddress',
            'UserPrincipalName',
            'ExternalDirectoryObjectId',
            'Alias',
            'Guid',
            'ExchangeGuid',
            'DistinguishedName',
            'Name'
        )) {
            $values += Get-SafeProperty -InputObject $raw -Name $propertyName
        }
    }

    foreach ($value in $values) {
        $text = (ConvertTo-PlainString $value).Trim()
        if ($text) {
            $keys[$text.ToLowerInvariant()] = $true
            if ($text -match '\\') {
                $keys[(($text -split '\\')[-1]).ToLowerInvariant()] = $true
            }
        }
    }

    return $keys
}
function Test-MailboxPermissionSubjectIdentity {
    param(
        [Parameter(Mandatory = $true)][AllowNull()]$Value,
        [Parameter(Mandatory = $true)][hashtable]$IdentityKeys
    )

    if ($null -eq $Value) { return $false }

    foreach ($item in @($Value)) {
        if ($null -eq $item) { continue }

        $candidateValues = @($item)
        foreach ($propertyName in @(
            'PrimarySmtpAddress',
            'UserPrincipalName',
            'ExternalDirectoryObjectId',
            'Alias',
            'Guid',
            'ExchangeGuid',
            'DistinguishedName',
            'Name'
        )) {
            $candidateValues += Get-SafeProperty -InputObject $item -Name $propertyName
        }

        foreach ($candidateValue in $candidateValues) {
            $text = (ConvertTo-PlainString $candidateValue).Trim()
            if (-not $text) { continue }
            if ($IdentityKeys.ContainsKey($text.ToLowerInvariant())) { return $true }
            if ($text -match '\\' -and $IdentityKeys.ContainsKey((($text -split '\\')[-1]).ToLowerInvariant())) {
                return $true
            }
        }
    }

    return $false
}
function Get-TargetedMailboxPermissionStates {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [Parameter(Mandatory = $true)]
        [ValidateSet('FullAccess', 'SendAs', 'SendOnBehalf')]
        [string[]]$Permissions,
        [switch]$StrictRead
    )

    $states = @{}
    $identityKeys = $null

    foreach ($permission in @($Permissions | Select-Object -Unique)) {
        switch ($permission) {
            'FullAccess' {
                try {
                    if (Get-Command Get-EXOMailboxPermission -ErrorAction SilentlyContinue) {
                        $entries = @(Get-EXOMailboxPermission -Identity $Target.Identity -User $Subject.Identity -ResultSize Unlimited -ErrorAction Stop)
                    }
                    else {
                        $entries = @(Get-MailboxPermission -Identity $Target.Identity -User $Subject.Identity -ErrorAction Stop)
                    }
                    $states[$permission] = @($entries | Where-Object {
                        -not (Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsInherited' -DefaultValue $false)) -and
                        -not (Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'Deny' -DefaultValue $false)) -and
                        (Test-AccessRight -AccessRights (Get-SafeProperty -InputObject $_ -Name 'AccessRights' -DefaultValue @()) -RequiredRight 'FullAccess')
                    }).Count -gt 0
                }
                catch {
                    if ((Test-PermissionQueryNoResultsError -ErrorRecord $_) -or (-not $StrictRead -and (Test-NotFoundError -ErrorRecord $_))) {
                        $states[$permission] = $false
                    }
                    else {
                        throw
                    }
                }
            }
            'SendAs' {
                try {
                    if (Get-Command Get-EXORecipientPermission -ErrorAction SilentlyContinue) {
                        $entries = @(Get-EXORecipientPermission -Identity $Target.Identity -Trustee $Subject.Identity -AccessRights SendAs -ResultSize Unlimited -ErrorAction Stop)
                    }
                    else {
                        $entries = @(Get-RecipientPermission -Identity $Target.Identity -Trustee $Subject.Identity -ErrorAction Stop)
                    }
                    $states[$permission] = @($entries | Where-Object {
                        -not (Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsInherited' -DefaultValue $false)) -and
                        (Test-AccessRight -AccessRights (Get-SafeProperty -InputObject $_ -Name 'AccessRights' -DefaultValue @()) -RequiredRight 'SendAs')
                    }).Count -gt 0
                }
                catch {
                    if ((Test-PermissionQueryNoResultsError -ErrorRecord $_) -or (-not $StrictRead -and (Test-NotFoundError -ErrorRecord $_))) {
                        $states[$permission] = $false
                    }
                    else {
                        throw
                    }
                }
            }
            'SendOnBehalf' {
                $mailbox = Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
                if ($StrictRead -and (-not $mailbox -or -not $mailbox.PSObject.Properties['GrantSendOnBehalfTo'])) {
                    throw 'Send on Behalf was not returned for the selected mailbox.'
                }
                if ($null -eq $identityKeys) {
                    $identityKeys = Get-MailboxPermissionSubjectIdentityKeys -Subject $Subject
                }
                $states[$permission] = Test-MailboxPermissionSubjectIdentity `
                    -Value (Get-SafeProperty -InputObject $mailbox -Name 'GrantSendOnBehalfTo' -DefaultValue @()) `
                    -IdentityKeys $identityKeys
            }
        }
    }

    return $states
}
function Get-MailboxPermissionVerificationOffsets {
    $remaining = $script:PermissionVerificationTimeoutSeconds
    $offsets = New-Object System.Collections.Generic.List[int]
    $offsets.Add(0)
    $elapsed = 0

    foreach ($plannedDelay in @(2, 4, 6, 8)) {
        if ($remaining -le 0) { break }
        $delay = [Math]::Min($plannedDelay, $remaining)
        $elapsed += $delay
        $offsets.Add([int]$elapsed)
        $remaining -= $delay
    }

    while ($remaining -gt 0) {
        $delay = [Math]::Min(10, $remaining)
        $elapsed += $delay
        $offsets.Add([int]$elapsed)
        $remaining -= $delay
    }

    return $offsets.ToArray()
}
function Invoke-MailboxPermissionWrite {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [Parameter(Mandatory = $true)]
        [ValidateSet('FullAccess', 'SendAs', 'SendOnBehalf')]
        [string]$Permission,
        [Parameter(Mandatory = $true)][bool]$Present,
        [bool]$AutoMapping = $true
    )

    switch ($Permission) {
        'FullAccess' {
            if ($Present) {
                Add-MailboxPermission -Identity $Target.Identity -User $Subject.Identity -AccessRights FullAccess -InheritanceType All -AutoMapping $AutoMapping -Confirm:$false -ErrorAction Stop | Out-Null
            }
            else {
                Remove-MailboxPermission -Identity $Target.Identity -User $Subject.Identity -AccessRights FullAccess -InheritanceType All -Confirm:$false -WarningAction SilentlyContinue -ErrorAction Stop | Out-Null
            }
        }
        'SendAs' {
            if ($Present) {
                Add-RecipientPermission -Identity $Target.Identity -Trustee $Subject.Identity -AccessRights SendAs -Confirm:$false -ErrorAction Stop | Out-Null
            }
            else {
                Remove-RecipientPermission -Identity $Target.Identity -Trustee $Subject.Identity -AccessRights SendAs -Confirm:$false -WarningAction SilentlyContinue -ErrorAction Stop | Out-Null
            }
        }
        'SendOnBehalf' {
            if ($Present) {
                $update = @{ Add = $Subject.Identity }
            }
            else {
                $update = @{ Remove = $Subject.Identity }
            }
            Set-Mailbox -Identity $Target.Identity -GrantSendOnBehalfTo $update -ErrorAction Stop
        }
    }
}
function Set-MailboxPermissionsSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [Parameter(Mandatory = $true)]
        [ValidateSet('FullAccess', 'SendAs', 'SendOnBehalf')]
        [string[]]$Permissions,
        [Parameter(Mandatory = $true)][bool]$Present,
        [bool]$AutoMapping = $true,
        [switch]$DeferAudit
    )

    $requestedPermissions = @($Permissions | Select-Object -Unique)
    $action = if ($Present) { 'GrantPermission' } else { 'RevokePermission' }
    $desiredState = if ($Present) { 'Present' } else { 'Absent' }
    $operationStates = @{}

    try {
        $currentStates = Get-TargetedMailboxPermissionStates -Target $Target -Subject $Subject -Permissions $requestedPermissions -StrictRead
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        foreach ($permission in $requestedPermissions) {
            $details = if ($permission -eq 'FullAccess' -and $Present) { 'AutoMapping=' + $AutoMapping } else { '' }
            $outcome = New-ExchangeChangeOutcome $permission $null $desiredState $null $false 'Failed' "Pre-write read failed: $message"
            Publish-ExchangeChangeOutcome $Target $Subject $action $outcome $details -DeferAudit:$DeferAudit
        }
        return
    }

    foreach ($permission in $requestedPermissions) {
        $previousState = if ([bool]$currentStates[$permission]) { 'Present' } else { 'Absent' }
        $details = if ($permission -eq 'FullAccess' -and $Present) { 'AutoMapping=' + $AutoMapping } else { '' }
        $operationStates[$permission] = @{
            Previous = $previousState; Observed = $previousState; Details = $details; Accepted = $null; Reason = ''
            Result = if ($previousState -eq $desiredState) { 'NoChange' } else { 'NotAttempted' }
        }
    }

    foreach ($permission in $requestedPermissions) {
        $state = $operationStates[$permission]
        if ($state.Result -eq 'NoChange') { continue }
        for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
            if ($attempt -gt 1) {
                try {
                    $beforeRetry = Get-TargetedMailboxPermissionStates -Target $Target -Subject $Subject -Permissions @($permission) -StrictRead
                    $state.Observed = if ($beforeRetry[$permission]) { 'Present' } else { 'Absent' }
                    if ($state.Observed -eq $desiredState) { $state.Result='SuccessAfterVerification'; $state.Accepted=$null; break }
                }
                catch { $state.Observed=$null; $state.Reason += '; pre-retry read failed: ' + (Get-ExceptionText $_); break }
            }
            try {
                Invoke-MailboxPermissionWrite -Target $Target -Subject $Subject -Permission $permission -Present $Present -AutoMapping $AutoMapping | Out-Null
                $state.Accepted = $true
                $state.Result = 'PendingPropagation'
                $state.Reason = 'Write accepted; the requested direct right was not visible before the verification timeout.'
                break
            }
            catch {
                $writeError = $_
                $state.Reason = Get-ExceptionText $writeError
                $rejected = Test-ExchangeWriteRejection $state.Reason
                $state.Accepted = if ($rejected) { $false }
                $state.Result = if ($rejected) { 'Failed' } else { 'VerificationFailed' }
                Start-Sleep -Seconds 2
                try {
                    $stateCheck = Get-TargetedMailboxPermissionStates -Target $Target -Subject $Subject -Permissions @($permission) -StrictRead
                    $state.Observed = if ($stateCheck[$permission]) { 'Present' } else { 'Absent' }
                    if ($state.Observed -eq $desiredState) { $state.Result = 'SuccessAfterVerification'; $state.Accepted = $null; break }
                }
                catch { $state.Observed = $null; $state.Reason += '; read after write error failed: ' + (Get-ExceptionText $_); break }
                if (-not $rejected -or -not (Test-TransientError $writeError)) { break }
            }
        }
    }

    if (@($operationStates.Values | Where-Object { $_.Accepted -eq $true }).Count) {
        $verificationStopwatch = [System.Diagnostics.Stopwatch]::StartNew()
        foreach ($offset in @(Get-MailboxPermissionVerificationOffsets)) {
            $unverified = @($requestedPermissions | Where-Object {
                $operationStates[$_].Accepted -eq $true -and $operationStates[$_].Result -ne 'Success'
            })
            if ($unverified.Count -eq 0) { break }
            $remainingMilliseconds = ([int64]$offset * 1000) - $verificationStopwatch.ElapsedMilliseconds
            if ($remainingMilliseconds -gt 0) {
                Start-Sleep -Milliseconds ([int]$remainingMilliseconds)
            }

            foreach ($permission in $unverified) {
                $state = $operationStates[$permission]
                try {
                    $verificationStates = Get-TargetedMailboxPermissionStates -Target $Target -Subject $Subject -Permissions @($permission) -StrictRead
                    $state.Observed = if ($verificationStates[$permission]) { 'Present' } else { 'Absent' }
                    if ($state.Observed -eq $desiredState) { $state.Result = 'Success'; $state.Reason = '' }
                    else {
                        $state.Result = 'PendingPropagation'
                        $state.Reason = 'Write accepted; the requested direct right was not visible before the verification timeout.'
                    }
                }
                catch {
                    $state.Observed = $null; $state.Result = 'VerificationFailed'
                    $state.Reason = 'Write accepted; read-back failed: ' + (Get-ExceptionText $_)
                }
            }
        }
        $verificationStopwatch.Stop()
    }

    foreach ($permission in $requestedPermissions) {
        $state = $operationStates[$permission]
        $outcome = New-ExchangeChangeOutcome $permission $state.Previous $desiredState $state.Observed $state.Accepted $state.Result $state.Reason
        Publish-ExchangeChangeOutcome $Target $Subject $action $outcome $state.Details -DeferAudit:$DeferAudit
    }
}
function Get-CalendarPermissionState {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [Parameter(Mandatory = $true)]$CalendarFolder
    )

    try {
        $entry = Invoke-ReadWithRetry -Operation 'Read calendar permission for selected user' -ScriptBlock {
            Get-MailboxFolderPermission -Identity $CalendarFolder.Identity -User $Subject.Identity -ErrorAction Stop
        }
    }
    catch {
        if (Test-CalendarPermissionEntryNotFoundError -ErrorRecord $_) {
            return [pscustomobject]@{
                Exists                 = $false
                AccessRights           = ''
                SharingPermissionFlags = ''
            }
        }
        throw
    }

    if (-not $entry) {
        return [pscustomobject]@{
            Exists                 = $false
            AccessRights           = ''
            SharingPermissionFlags = ''
        }
    }

    $sharingFlags = ConvertTo-StringList (Get-SafeProperty -InputObject $entry -Name 'SharingPermissionFlags' -DefaultValue @())
    if (-not $sharingFlags) {
        $sharingFlags = 'None'
    }
    return [pscustomobject]@{
        Exists                 = $true
        AccessRights           = ConvertTo-StringList (Get-SafeProperty -InputObject $entry -Name 'AccessRights' -DefaultValue @())
        SharingPermissionFlags = $sharingFlags
    }
}
function Test-CalendarPermissionState {
    param(
        [Parameter(Mandatory = $true)]$State,
        [Parameter(Mandatory = $true)][bool]$DesiredPresent,
        [string]$DesiredAccessRights = '',
        [string[]]$DesiredSharingFlags = @()
    )

    if (-not $DesiredPresent) {
        return (-not $State.Exists)
    }
    if (-not $State.Exists) {
        return $false
    }

    if (-not (Test-AccessRight -AccessRights $State.AccessRights -RequiredRight $DesiredAccessRights)) {
        return $false
    }

    $shouldBeDelegate = $DesiredSharingFlags -contains 'Delegate'
    $shouldViewPrivateItems = $DesiredSharingFlags -contains 'CanViewPrivateItems'
    $isDelegate = Test-AccessRight -AccessRights $State.SharingPermissionFlags -RequiredRight 'Delegate'
    $canViewPrivateItems = Test-AccessRight -AccessRights $State.SharingPermissionFlags -RequiredRight 'CanViewPrivateItems'

    return ($isDelegate -eq $shouldBeDelegate -and $canViewPrivateItems -eq $shouldViewPrivateItems)
}
function ConvertTo-CalendarPermissionStateText {
    param([Parameter(Mandatory = $true)]$State)

    if (-not $State.Exists) {
        return 'Absent'
    }

    $flags = $State.SharingPermissionFlags
    if (-not $flags) {
        $flags = 'None'
    }
    return ('AccessRights={0}; SharingPermissionFlags={1}' -f $State.AccessRights, $flags)
}
function Set-CalendarPermissionOnce {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [Parameter(Mandatory = $true)]$CalendarFolder,
        [Parameter(Mandatory = $true)][bool]$Present,
        [string]$AccessRights = '',
        [string[]]$SharingPermissionFlags = @()
    )

    $currentState = Get-CalendarPermissionState -Target $Target -Subject $Subject -CalendarFolder $CalendarFolder
    if (-not $Present) {
        if ($currentState.Exists) {
            Remove-MailboxFolderPermission -Identity $CalendarFolder.Identity -User $Subject.Identity -Confirm:$false -WarningAction SilentlyContinue -ErrorAction Stop | Out-Null
        }
        return
    }

    $desiredDelegate = $SharingPermissionFlags -contains 'Delegate'
    $currentDelegate = $currentState.Exists -and (Test-AccessRight -AccessRights $currentState.SharingPermissionFlags -RequiredRight 'Delegate')

    if (-not $currentState.Exists) {
        if ($desiredDelegate) {
            Add-MailboxFolderPermission -Identity $CalendarFolder.Identity -User $Subject.Identity -AccessRights Editor -SharingPermissionFlags $SharingPermissionFlags -Confirm:$false -ErrorAction Stop | Out-Null
        }
        elseif ($AccessRights -eq 'Editor') {
            Add-MailboxFolderPermission -Identity $CalendarFolder.Identity -User $Subject.Identity -AccessRights Editor -SharingPermissionFlags None -Confirm:$false -ErrorAction Stop | Out-Null
        }
        else {
            Add-MailboxFolderPermission -Identity $CalendarFolder.Identity -User $Subject.Identity -AccessRights $AccessRights -Confirm:$false -ErrorAction Stop | Out-Null
        }
        return
    }

    # Exchange only accepts SharingPermissionFlags with Editor. Remove the
    # delegate flag first before changing an existing delegate to another role.
    if ($currentDelegate -and -not $desiredDelegate -and $AccessRights -ne 'Editor') {
        Set-MailboxFolderPermission -Identity $CalendarFolder.Identity -User $Subject.Identity -AccessRights Editor -SharingPermissionFlags None -Confirm:$false -ErrorAction Stop | Out-Null
    }

    if ($desiredDelegate) {
        Set-MailboxFolderPermission -Identity $CalendarFolder.Identity -User $Subject.Identity -AccessRights Editor -SharingPermissionFlags $SharingPermissionFlags -Confirm:$false -ErrorAction Stop | Out-Null
    }
    elseif ($AccessRights -eq 'Editor') {
        Set-MailboxFolderPermission -Identity $CalendarFolder.Identity -User $Subject.Identity -AccessRights Editor -SharingPermissionFlags None -Confirm:$false -ErrorAction Stop | Out-Null
    }
    else {
        Set-MailboxFolderPermission -Identity $CalendarFolder.Identity -User $Subject.Identity -AccessRights $AccessRights -Confirm:$false -ErrorAction Stop | Out-Null
    }
}
function Set-CalendarPermissionSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Subject,
        [Parameter(Mandatory = $true)][bool]$Present,
        [ValidateSet('AvailabilityOnly', 'LimitedDetails', 'Reviewer', 'Contributor', 'NonEditingAuthor', 'Author', 'PublishingAuthor', 'Editor', 'PublishingEditor', 'Owner')]
        [string]$AccessRights = 'Reviewer',
        [string[]]$SharingPermissionFlags = @()
    )

    if ($SharingPermissionFlags -contains 'Delegate') {
        $AccessRights = 'Editor'
    }

    $requestedState = if ($Present) {
        $desiredFlagsText = if ($SharingPermissionFlags.Count -gt 0) { $SharingPermissionFlags -join ', ' } else { 'None' }
        'AccessRights={0}; SharingPermissionFlags={1}' -f $AccessRights, $desiredFlagsText
    }
    else {
        'Absent'
    }

    $correlationId = [guid]::NewGuid().ToString()
    try {
        $calendarFolder = Get-PrimaryCalendarFolder -Target $Target
        $initialState = Get-CalendarPermissionState -Target $Target -Subject $Subject -CalendarFolder $calendarFolder
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        $preCheckAction = if ($Present) { 'GrantOrUpdateCalendarPermission' } else { 'RevokeCalendarPermission' }
        Write-AuditRecord -Action $preCheckAction -Target $Target -Subject $Subject -Permission 'Calendar' -PreviousState 'Unknown' -RequestedState $requestedState -Result 'PreCheckFailed' -Verified $false -CorrelationId $correlationId -ErrorMessage $message
        throw
    }

    $action = if (-not $Present) {
        'RevokeCalendarPermission'
    }
    elseif ($initialState.Exists) {
        'UpdateCalendarPermission'
    }
    else {
        'GrantCalendarPermission'
    }
    $previousState = ConvertTo-CalendarPermissionStateText -State $initialState
    $details = 'CalendarFolder=' + $calendarFolder.Identity

    if (Test-CalendarPermissionState -State $initialState -DesiredPresent $Present -DesiredAccessRights $AccessRights -DesiredSharingFlags $SharingPermissionFlags) {
        Write-Host ("No change required: calendar permission is already {0}." -f $requestedState) -ForegroundColor Yellow
        Write-AuditRecord -Action $action -Target $Target -Subject $Subject -Permission 'Calendar' -PreviousState $previousState -RequestedState $requestedState -Result 'NoChange' -Verified $true -CorrelationId $correlationId -Details $details
        return
    }

    $lastError = $null
    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        if ($attempt -gt 1) {
            $currentState = Get-CalendarPermissionState -Target $Target -Subject $Subject -CalendarFolder $calendarFolder
            if (Test-CalendarPermissionState -State $currentState -DesiredPresent $Present -DesiredAccessRights $AccessRights -DesiredSharingFlags $SharingPermissionFlags) {
                Write-Host 'The requested calendar state was confirmed before retrying; no duplicate write was sent.' -ForegroundColor Green
                Write-AuditRecord -Action $action -Target $Target -Subject $Subject -Permission 'Calendar' -PreviousState $previousState -RequestedState $requestedState -Result 'SuccessAfterVerification' -Verified $true -CorrelationId $correlationId -Details $details
                return
            }
        }

        $writeHadTransientError = $false
        try {
            Set-CalendarPermissionOnce -Target $Target -Subject $Subject -CalendarFolder $calendarFolder -Present $Present -AccessRights $AccessRights -SharingPermissionFlags $SharingPermissionFlags
            $lastError = $null
        }
        catch {
            $writeError = $_
            $lastError = $writeError
            $writeHadTransientError = Test-TransientError -ErrorRecord $writeError
            if (-not $writeHadTransientError) {
                Start-Sleep -Seconds 2
                try {
                    $currentState = Get-CalendarPermissionState -Target $Target -Subject $Subject -CalendarFolder $calendarFolder
                    if (Test-CalendarPermissionState -State $currentState -DesiredPresent $Present -DesiredAccessRights $AccessRights -DesiredSharingFlags $SharingPermissionFlags) {
                        Write-Host 'The calendar write returned an error, but the requested state is verified.' -ForegroundColor Green
                        Write-AuditRecord -Action $action -Target $Target -Subject $Subject -Permission 'Calendar' -PreviousState $previousState -RequestedState $requestedState -Result 'SuccessAfterVerification' -Verified $true -CorrelationId $correlationId -Details $details
                        return
                    }
                }
                catch {
                    # Preserve the original write error as the primary failure.
                }

                $message = Get-ExceptionText -ErrorRecord $writeError
                Write-AuditRecord -Action $action -Target $Target -Subject $Subject -Permission 'Calendar' -PreviousState $previousState -RequestedState $requestedState -Result 'Failed' -Verified $false -CorrelationId $correlationId -Details $details -ErrorMessage $message
                throw $writeError
            }
        }

        foreach ($delay in @(2, 4, 8)) {
            Start-Sleep -Seconds $delay
            $currentState = Get-CalendarPermissionState -Target $Target -Subject $Subject -CalendarFolder $calendarFolder
            if (Test-CalendarPermissionState -State $currentState -DesiredPresent $Present -DesiredAccessRights $AccessRights -DesiredSharingFlags $SharingPermissionFlags) {
                Write-Host ("Change completed and verified: calendar permission is {0}." -f $requestedState) -ForegroundColor Green
                Write-AuditRecord -Action $action -Target $Target -Subject $Subject -Permission 'Calendar' -PreviousState $previousState -RequestedState $requestedState -Result 'Success' -Verified $true -CorrelationId $correlationId -Details $details
                return
            }
        }

        if ($attempt -lt $script:WriteAttemptCount) {
            $reason = if ($writeHadTransientError) { 'a transient service error' } else { 'the calendar state could not yet be verified' }
            Write-Warning ("Retrying the calendar change safely after {0}; current state was checked first." -f $reason)
        }
    }

    $errorText = 'The calendar command completed without a permanent error, but the requested state could not be verified.'
    if ($lastError) {
        $errorText = Get-ExceptionText -ErrorRecord $lastError
    }
    Write-AuditRecord -Action $action -Target $Target -Subject $Subject -Permission 'Calendar' -PreviousState $previousState -RequestedState $requestedState -Result 'FailedVerification' -Verified $false -CorrelationId $correlationId -Details $details -ErrorMessage $errorText
    throw $errorText
}
function Show-TargetSummary {
    param([Parameter(Mandatory = $true)]$Target)

    Write-Host ''
    Write-Host 'Detected object' -ForegroundColor Cyan
    [pscustomobject]@{
        DisplayName = $Target.DisplayName
        Type        = $Target.Type
        Email       = $Target.PrimarySmtpAddress
        Alias       = $Target.Alias
        ObjectId    = $Target.ObjectId
        Backend     = $Target.Backend
    } | Format-List | Out-Host
}
function Get-TargetTypeDisplayName {
    param([Parameter(Mandatory = $true)][string]$RecipientType)

    switch ($RecipientType) {
        'UserMailbox' { return 'User mailbox' }
        'SharedMailbox' { return 'Shared mailbox' }
        'MailUniversalDistributionGroup' { return 'Distribution group' }
        'MailUniversalSecurityGroup' { return 'Mail-enabled security group' }
        'MailUser' { return 'Mail user' }
        'MailContact' { return 'Mail contact' }
        default { return $RecipientType }
    }
}
function Show-CurrentTargetBanner {
    param([Parameter(Mandatory = $true)]$Target)

    $identity = if ($Target.PrimarySmtpAddress) { $Target.PrimarySmtpAddress } else { $Target.Identity }
    Write-Host ''
    Write-Host ("Currently managing: {0} <{1}>" -f $Target.DisplayName, $identity) -ForegroundColor Cyan
    Write-Host ("Object type       : {0}" -f (Get-TargetTypeDisplayName -RecipientType $Target.Type)) -ForegroundColor Gray
    Write-Host ''
}
function Show-Assignments {
    param([Parameter(Mandatory = $true)]$Target)

    $assignments = @(Get-TargetAssignments -Target $Target)
    if ($Target.Type -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup')) {
        $members = @($assignments | Where-Object { $_.AssignmentType -eq 'Member' })
        $owners = @($assignments | Where-Object { $_.AssignmentType -eq 'Owner' })

        Write-Host ''
        Write-Host 'Group members' -ForegroundColor Cyan
        if ($members.Count -gt 0) {
            $members | Select-Object DisplayName, Identity, RecipientTypeDetails, ObjectId | Format-Table -AutoSize | Out-Host
        }
        else {
            Write-Host 'No direct members were found.' -ForegroundColor Yellow
        }

        Write-Host ''
        Write-Host 'Group owners' -ForegroundColor Cyan
        if ($owners.Count -gt 0) {
            $owners | Select-Object DisplayName, Identity, RecipientTypeDetails, ObjectId | Format-Table -AutoSize | Out-Host
        }
        else {
            Write-Host 'No owners were found.' -ForegroundColor Yellow
        }
        return
    }

    if ($assignments.Count -eq 0) {
        $emptyMessage = if ($Target.Type -eq 'UserMailbox') {
            'No direct mailbox or primary-calendar permissions were found.'
        }
        else {
            'No direct members or delegates were found.'
        }
        Write-Host $emptyMessage -ForegroundColor Yellow
        return
    }

    if ($Target.Type -eq 'UserMailbox') {
        $mailboxAssignments = @($assignments | Where-Object { $_.FullAccess -or $_.SendAs -or $_.SendOnBehalf })
        $calendarAssignments = @($assignments | Where-Object { $_.CalendarAccessRights })

        Write-Host ''
        Write-Host 'Mailbox permissions' -ForegroundColor Cyan
        if ($mailboxAssignments.Count -gt 0) {
            $mailboxAssignments | Select-Object DisplayName, Identity, RecipientTypeDetails, FullAccess, SendAs, SendOnBehalf | Format-Table -AutoSize | Out-Host
        }
        else {
            Write-Host 'No direct mailbox delegates were found.' -ForegroundColor Yellow
        }

        Write-Host ''
        Write-Host 'Primary calendar permissions' -ForegroundColor Cyan
        if ($calendarAssignments.Count -gt 0) {
            $calendarAssignments | Select-Object DisplayName, Identity, RecipientTypeDetails, CalendarAccessRights, SharingPermissionFlags | Format-Table -AutoSize | Out-Host
        }
        else {
            Write-Host 'No direct user calendar permissions were found.' -ForegroundColor Yellow
        }
    }
    elseif ($Target.Type -eq 'SharedMailbox') {
        $assignments | Select-Object DisplayName, Identity, RecipientTypeDetails, FullAccess, SendAs, SendOnBehalf | Format-Table -AutoSize | Out-Host
    }
    else {
        $assignments | Select-Object DisplayName, Identity, RecipientTypeDetails, ObjectId | Format-Table -AutoSize | Out-Host
    }
}
function Export-Assignments {
    param([Parameter(Mandatory = $true)]$Target)

    Initialize-OutputDirectories
    $targetNameForFile = if ($Target.PrimarySmtpAddress) { $Target.PrimarySmtpAddress } else { $Target.DisplayName }
    $safeName = ConvertTo-SafeFileName -Value $targetNameForFile
    $path = Join-Path $script:ExportDirectory ('{0}-{1}-{2}.csv' -f $safeName, $Target.Type, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    try {
        $assignments = @(Get-TargetAssignments -Target $Target)
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        Write-AuditRecord -Action 'ExportAssignments' -Target $Target -Result 'Failed' -Verified $false -Details $path -ErrorMessage $message
        throw
    }

    $defaultAssignmentType = if ($Target.Type -in @('UserMailbox', 'SharedMailbox')) { 'Mailbox' } else { 'Member' }
    $exportRows = @($assignments | ForEach-Object {
        [pscustomobject][ordered]@{
            TargetDisplayName     = $Target.DisplayName
            TargetIdentity        = $Target.Identity
            TargetType            = $Target.Type
            TargetObjectId        = $Target.ObjectId
            MemberDisplayName     = $_.DisplayName
            MemberIdentity        = $_.Identity
            MemberObjectId        = $_.ObjectId
            MemberType            = $_.RecipientTypeDetails
            AssignmentType        = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'AssignmentType' -DefaultValue $defaultAssignmentType)
            FullAccess            = Get-SafeProperty -InputObject $_ -Name 'FullAccess' -DefaultValue ''
            SendAs                = Get-SafeProperty -InputObject $_ -Name 'SendAs' -DefaultValue ''
            SendOnBehalf          = Get-SafeProperty -InputObject $_ -Name 'SendOnBehalf' -DefaultValue ''
            CalendarAccessRights  = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'CalendarAccessRights')
            SharingPermissionFlags = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'SharingPermissionFlags')
            CalendarFolderIdentity = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'CalendarFolderIdentity')
            DataSource            = $_.Backend
            ExportedAtLocal       = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
            ExportedAtUtc         = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
        }
    })

    try {
        if ($exportRows.Count -gt 0) {
            $exportRows | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
        }
        else {
            $emptyRow = [pscustomobject][ordered]@{
                TargetDisplayName = $Target.DisplayName; TargetIdentity = $Target.Identity; TargetType = $Target.Type
                TargetObjectId = $Target.ObjectId; MemberDisplayName = ''; MemberIdentity = ''; MemberObjectId = ''
                MemberType = ''; AssignmentType = ''; FullAccess = ''; SendAs = ''; SendOnBehalf = ''
                CalendarAccessRights = ''; SharingPermissionFlags = ''; CalendarFolderIdentity = ''; DataSource = $Target.Backend
                ExportedAtLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz'); ExportedAtUtc = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
            }
            $emptyRow | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
        }
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        Write-AuditRecord -Action 'ExportAssignments' -Target $Target -Result 'Failed' -Verified $false -Details $path -ErrorMessage $message
        throw
    }

    Write-AuditRecord -Action 'ExportAssignments' -Target $Target -Result 'Success' -Verified $true -Details $path
    Write-Host ("Export created: {0}" -f $path) -ForegroundColor Green
}
function Confirm-Action {
    param(
        [Parameter(Mandatory = $true)][string]$Prompt,
        [Parameter(Mandatory = $true)][ValidateSet('Yes', 'No')][string]$Default
    )

    if ($script:ConnectionContext) { Write-Host $script:ConnectionContext -ForegroundColor Cyan }
    $suffix = if ($Default -eq 'Yes') { '[Y/n]' } else { '[y/N]' }
    while ($true) {
        $answer = (Read-Host ("{0} {1}" -f $Prompt, $suffix)).Trim()
        if ($answer -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        if ($answer -eq '0') { return $false }
        if ([string]::IsNullOrWhiteSpace($answer)) {
            return ($Default -eq 'Yes')
        }
        if ($answer -match '^(?i:y(es)?)$') {
            return $true
        }
        if ($answer -match '^(?i:n(o)?)$') {
            return $false
        }
        Write-Warning ("Enter Y or N. Press Enter to accept the default: {0}." -f $Default)
    }
}
function Read-RequiredText {
    param(
        [Parameter(Mandatory = $true)][string]$Prompt,
        [ValidateRange(1, 256)][int]$MaximumLength = 256
    )

    while ($true) {
        $value = Read-Host $Prompt
        if ([string]::IsNullOrWhiteSpace($value)) {
            Write-Warning 'A value is required.'
            continue
        }

        $value = $value.Trim()
        if ($value.Length -gt $MaximumLength) {
            Write-Warning ("The value must not exceed {0} characters." -f $MaximumLength)
            continue
        }

        return $value
    }
}
function Assert-MessageTraceCommands {
    $missingCommands = @(@('Get-MessageTraceV2') | Where-Object {
        -not (Get-Command -Name $_ -ErrorAction SilentlyContinue)
    })

    if ($missingCommands.Count -gt 0) {
        throw ("This Exchange Online session does not expose the required message-trace command(s): {0}. Update ExchangeOnlineManagement, reconnect Exchange Online, and try again." -f ($missingCommands -join ', '))
    }
}
function Get-MessageTraceFriendlyError {
    param([Parameter(Mandatory = $true)]$ErrorRecord)

    $text = Get-ExceptionText -ErrorRecord $ErrorRecord
    if ($text -match '(?i)(401|403|unauthori[sz]ed|access.?denied|insufficient.*permission|not.*assigned.*role)') {
        return "Exchange Online denied the message-trace request. The signed-in administrator might not have the required Exchange role permission. Details: $text"
    }
    if ($text -match '(?i)(429|too many requests|throttl)') {
        return "Exchange Online throttled the message-trace request after retries. Wait a few minutes or narrow the search. Details: $text"
    }
    if ($text -match '(?i)(older than 90 days|previous 90 days|cannot exceed 10 days|10 days worth)') {
        return "Exchange rejected the trace period. Searches can cover only the previous 90 days and no more than 10 days per Exchange request. Details: $text"
    }
    return $text
}
function Get-MessageTraceTimeZoneText {
    $timeZone = [TimeZoneInfo]::Local
    $offset = $timeZone.GetUtcOffset((Get-Date))
    $sign = if ($offset.Ticks -lt 0) { '-' } else { '+' }
    $absoluteOffset = $offset.Duration()
    return ('{0} (UTC{1}{2:00}:{3:00})' -f $timeZone.Id, $sign, $absoluteOffset.Hours, $absoluteOffset.Minutes)
}
function ConvertTo-MessageTraceUtc {
    param([Parameter(Mandatory = $true)][datetime]$LocalDateTime)

    if ($LocalDateTime.Kind -eq [DateTimeKind]::Utc) {
        return $LocalDateTime
    }
    if ($LocalDateTime.Kind -eq [DateTimeKind]::Local) {
        return $LocalDateTime.ToUniversalTime()
    }

    return [TimeZoneInfo]::ConvertTimeToUtc($LocalDateTime, [TimeZoneInfo]::Local)
}
function ConvertFrom-MessageTraceUtc {
    param([Parameter(Mandatory = $true)][datetime]$UtcDateTime)

    $normalizedUtc = $UtcDateTime
    if ($normalizedUtc.Kind -ne [DateTimeKind]::Utc) {
        # Exchange documents message-trace output timestamps as UTC, although
        # Windows PowerShell can deserialize them with an Unspecified kind.
        $normalizedUtc = [DateTime]::SpecifyKind($normalizedUtc, [DateTimeKind]::Utc)
    }

    return [TimeZoneInfo]::ConvertTimeFromUtc($normalizedUtc, [TimeZoneInfo]::Local)
}
function Get-MessageTraceReceivedUtc {
    param([Parameter(Mandatory = $true)]$Trace)

    $receivedValue = Get-SafeProperty -InputObject $Trace -Name 'Received'
    if ($null -eq $receivedValue) {
        return [DateTime]::MinValue
    }

    return (ConvertFrom-ExchangeTraceTimestamp $receivedValue)
}
function ConvertFrom-ExchangeTraceTimestamp {
    param($Value)
    if ($null -eq $Value) { return [datetime]::MinValue }
    if ($Value -is [datetimeoffset]) { return $Value.UtcDateTime }
    if ($Value -is [datetime]) {
        # An unspecified Exchange timestamp represents UTC. A date already marked
        # Local may be the result of deserializing a value supplied with an offset.
        if ($Value.Kind -eq [DateTimeKind]::Local) { return $Value.ToUniversalTime() }
        return [datetime]::SpecifyKind($Value, [DateTimeKind]::Utc)
    }
    [datetimeoffset]$instant = [datetimeoffset]::MinValue
    if ([datetimeoffset]::TryParse([string]$Value,[Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::AssumeUniversal,[ref]$instant)) { return $instant.UtcDateTime }
    return [datetime]::MinValue
}
function Format-MessageTraceLocalTime {
    param([Parameter(Mandatory = $true)][datetime]$UtcDateTime)

    if ($UtcDateTime -eq [DateTime]::MinValue) {
        return ''
    }
    return ([DateTimeOffset]$UtcDateTime).ToLocalTime().ToString('dd/MM/yyyy HH:mm:ss zzz')
}
function Test-MessageTraceSmtpAddress {
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$Value)

    try {
        $parsedAddress = [System.Net.Mail.MailAddress]$Value
        return ($Value -notmatch '[\s\x00-\x1f\x7f,;|]' -and $parsedAddress.Address -ieq $Value -and $parsedAddress.Address.Contains('@'))
    }
    catch {
        return $false
    }
}
function Test-MessageTraceSenderDomainFilter {
    param([Parameter(Mandatory = $true)][string]$Value)

    $normalizedValue = $Value.Trim()
    if ($normalizedValue -notmatch '^\*@(.+)$') {
        return $false
    }

    $domain = $Matches[1]
    if ($domain.Length -gt 253 -or $domain.Contains('..')) {
        return $false
    }

    $labels = @($domain.Split('.'))
    if ($labels.Count -lt 2) {
        return $false
    }

    foreach ($label in $labels) {
        if ($label.Length -lt 1 -or $label.Length -gt 63) {
            return $false
        }
        if ($label -notmatch '^[A-Za-z0-9](?:[A-Za-z0-9-]*[A-Za-z0-9])?$') {
            return $false
        }
    }

    return $true
}
function Resolve-MessageTraceAddressInput {
    param([Parameter(Mandatory = $true)][string]$InputText)

    $value = $InputText.Trim()
    if ($value.Contains('@')) {
        if (-not (Test-MessageTraceSmtpAddress -Value $value)) {
            throw "'$value' is not a valid SMTP email address."
        }

        $recipient = if (-not $QuickLookup) { Resolve-ExchangeRecipientSearch -SearchText $value -OperationLabel 'message trace' }
        if ($recipient) {
            $smtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')
            if (-not [string]::IsNullOrWhiteSpace($smtpAddress)) {
                return [pscustomobject]@{
                    Address        = $smtpAddress
                    DisplayName    = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'DisplayName')
                    Type           = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'RecipientTypeDetails')
                    IsInternal     = $true
                    IsDomainFilter = $false
                }
            }
        }

        $parsedAddress = [System.Net.Mail.MailAddress]$value
        return [pscustomobject]@{
            Address        = $parsedAddress.Address
            DisplayName    = ''
            Type           = if ($QuickLookup) { 'LiteralSmtpAddress' } else { 'ExternalSmtpAddress' }
            IsInternal     = $false
            IsDomainFilter = $false
        }
    }

    $recipient = Resolve-ExchangeRecipientSearch -SearchText $value -OperationLabel 'message trace'
    if (-not $recipient) {
        return $null
    }

    $smtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')
    if ([string]::IsNullOrWhiteSpace($smtpAddress)) {
        throw "'$value' resolved to an Exchange recipient without a primary SMTP address."
    }

    return [pscustomobject]@{
        Address        = $smtpAddress
        DisplayName    = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'DisplayName')
        Type           = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'RecipientTypeDetails')
        IsInternal     = $true
        IsDomainFilter = $false
    }
}
function Read-MessageTraceAddress {
    param(
        [Parameter(Mandatory = $true)][string]$Label,
        [switch]$Optional,
        [switch]$AllowSenderDomainFilter
    )

    while ($true) {
        $suffix = if ($Optional) { ' (optional; Enter to skip; 0 to cancel)' } else { ' (0 to cancel)' }
        $inputDescription = if ($AllowSenderDomainFilter) {
            'name, email address, or domain pattern such as *@microsoft.com'
        }
        else {
            'name or email address'
        }
        $inputText = (Read-Host ("{0} {1}{2}" -f $Label, $inputDescription, $suffix)).Trim()
        if ($inputText -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        if ($inputText -eq '0') {
            $script:MessageTraceWizardCancelled = $true
            return $null
        }
        if ([string]::IsNullOrWhiteSpace($inputText)) {
            if ($Optional) {
                return $null
            }
            if ($AllowSenderDomainFilter) {
                Write-Warning 'Enter a name, SMTP email address, or sender-domain pattern such as *@microsoft.com.'
            }
            else {
                Write-Warning 'Enter a name or SMTP email address.'
            }
            continue
        }

        if ($inputText.Contains('*')) {
            if (-not $AllowSenderDomainFilter) {
                Write-Warning 'Wildcard domain filters are supported only for the sender. Enter an exact recipient name or email address.'
                continue
            }
            if (-not (Test-MessageTraceSenderDomainFilter -Value $inputText)) {
                Write-Warning ("'{0}' is not a supported sender-domain filter. Use exactly *@domain, for example *@microsoft.com." -f $inputText)
                continue
            }

            $normalizedFilter = $inputText.ToLowerInvariant()
            Write-Host ("Using sender-domain trace filter: {0}" -f $normalizedFilter) -ForegroundColor Cyan
            Write-Host 'Recipient-directory lookup skipped.' -ForegroundColor DarkGray
            return [pscustomobject]@{
                Address        = $normalizedFilter
                DisplayName    = ''
                Type           = 'SenderDomainFilter'
                IsInternal     = $false
                IsDomainFilter = $true
            }
        }

        try {
            $script:ExchangeSearchCancelled = $false
            $resolved = Resolve-MessageTraceAddressInput -InputText $inputText
            if ($script:ExchangeSearchCancelled) {
                $script:MessageTraceWizardCancelled = $true
                return $null
            }
            if (-not $resolved) {
                Write-Warning ("No Exchange recipient matched '{0}'. Enter an SMTP address directly for an external sender or recipient." -f $inputText)
                continue
            }

            if ($resolved.IsInternal) {
                Write-Host ("Resolved {0}: {1} <{2}>" -f $Label.ToLowerInvariant(), $resolved.DisplayName, $resolved.Address) -ForegroundColor Cyan
            }
            else {
                Write-Host ("Using literal SMTP address: {0} (not verified in the directory)" -f $resolved.Address) -ForegroundColor Cyan
            }
            return $resolved
        }
        catch {
            Write-Warning (Get-ExceptionText -ErrorRecord $_)
        }
    }
}
function Read-MessageTraceStatus {
    Write-Host ''
    Write-Host 'Delivery status'
    Write-Host '[1] Any status [default]'
    Write-Host '[2] Delivered'
    Write-Host '[3] Expanded'
    Write-Host '[4] Failed'
    Write-Host '[5] Filtered as spam'
    Write-Host '[6] Getting status'
    Write-Host '[7] Pending'
    Write-Host '[8] Quarantined'
    Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Cancel'

    while ($true) {
        $selection = (Read-Host 'Status selection [1]').Trim()
        if (-not $selection) { $selection = '1' }
        switch ($selection) {
            '0' {
                $script:MessageTraceWizardCancelled = $true
                return ''
            }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            '1' { return '' }
            '2' { return 'Delivered' }
            '3' { return 'Expanded' }
            '4' { return 'Failed' }
            '5' { return 'FilteredAsSpam' }
            '6' { return 'GettingStatus' }
            '7' { return 'Pending' }
            '8' { return 'Quarantined' }
            default { Write-Warning 'Enter a number from 0 through 8.' }
        }
    }
}
function Read-MessageTraceSubjectFilter {
    $subject = (Read-Host 'Subject text (optional; Enter to skip)').Trim()
    if ($subject -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
    if ($subject -eq '0') { $script:MessageTraceWizardCancelled = $true; return $null }
    if (-not $subject) {
        return $null
    }

    Write-Host ''
    Write-Host 'Subject matching'
    Write-Host '[1] Contains [default]'
    Write-Host '[2] Starts with'
    Write-Host '[3] Ends with'
    Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Cancel'

    while ($true) {
        $selection = (Read-Host 'Subject matching [1]').Trim()
        if (-not $selection) { $selection = '1' }
        switch ($selection) {
            '0' {
                $script:MessageTraceWizardCancelled = $true
                return $null
            }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            '1' { return [pscustomobject]@{ Subject = $subject; FilterType = 'Contains' } }
            '2' { return [pscustomobject]@{ Subject = $subject; FilterType = 'StartsWith' } }
            '3' { return [pscustomobject]@{ Subject = $subject; FilterType = 'EndsWith' } }
            default { Write-Warning 'Enter 0, 1, 2, or 3.' }
        }
    }
}
function Read-MessageTraceIpAddress {
    param([Parameter(Mandatory = $true)][string]$Label)

    while ($true) {
        $value = (Read-Host ("{0} (optional; Enter to skip)" -f $Label)).Trim()
        if ($value -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        if ($value -eq '0') { $script:MessageTraceWizardCancelled = $true; return '' }
        if (-not $value) {
            return ''
        }

        $parsedAddress = $null
        if ([System.Net.IPAddress]::TryParse($value, [ref]$parsedAddress)) {
            return $parsedAddress.ToString()
        }
        Write-Warning "'$value' is not a valid IPv4 or IPv6 address."
    }
}
function Read-LocalMessageTraceDateTime {
    param(
        [Parameter(Mandatory = $true)][string]$Prompt,
        $DefaultValue = $null
    )

    [string[]]$formats = @(
        'd/M/yyyy H:mm',
        'd/M/yyyy HH:mm',
        'dd/MM/yyyy H:mm',
        'dd/MM/yyyy HH:mm',
        'yyyy-MM-dd H:mm',
        'yyyy-MM-dd HH:mm'
    )

    while ($true) {
        $promptText = $Prompt
        if ($null -ne $DefaultValue) {
            $promptText = '{0} [{1}]' -f $Prompt, ([datetime]$DefaultValue).ToString('dd/MM/yyyy HH:mm')
        }

        $value = (Read-Host $promptText).Trim()
        if ($value -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        if (-not $value -and $null -ne $DefaultValue) {
            return [DateTime]::SpecifyKind(([datetime]$DefaultValue), [DateTimeKind]::Local)
        }
        if ($value -eq '0') {
            $script:MessageTraceWizardCancelled = $true
            return [DateTime]::MinValue
        }

        $parsed = [DateTime]::MinValue
        $parsedSuccessfully = [DateTime]::TryParseExact(
            $value,
            $formats,
            [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::AllowWhiteSpaces,
            [ref]$parsed
        )
        if (-not $parsedSuccessfully) {
            $parsedSuccessfully = [DateTime]::TryParse(
                $value,
                [Globalization.CultureInfo]::CurrentCulture,
                [Globalization.DateTimeStyles]::AllowWhiteSpaces,
                [ref]$parsed
            )
        }

        if ($parsedSuccessfully) {
            return [DateTime]::SpecifyKind($parsed, [DateTimeKind]::Local)
        }
        Write-Warning 'Enter a local date and time such as 24/07/2026 14:30, or enter 0 to cancel.'
    }
}
function Read-MessageTracePeriod {
    while ($true) {
        Write-Host ''
        Write-Host 'Trace period'
        Write-Host '[1] Last 2 hours'
        Write-Host '[2] Last 24 hours [default]'
        Write-Host '[3] Last 48 hours'
        Write-Host '[4] Last 7 days'
        Write-Host '[5] Last 10 days'
        Write-Host '[6] Custom date and time'
        Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Cancel'

        $selection = (Read-Host 'Selection [2]').Trim()
        if (-not $selection) { $selection = '2' }
        $now = Get-Date
        $selectionIsValid = $true
        switch ($selection) {
            '0' {
                $script:MessageTraceWizardCancelled = $true
                return $null
            }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            '1' { $start = $now.AddHours(-2); $label = 'Last 2 hours' }
            '2' { $start = $now.AddHours(-24); $label = 'Last 24 hours' }
            '3' { $start = $now.AddHours(-48); $label = 'Last 48 hours' }
            '4' { $start = $now.AddDays(-7); $label = 'Last 7 days' }
            '5' { $start = $now.AddDays(-10); $label = 'Last 10 days' }
            '6' {
                Write-Host ''
                Write-Host ("Enter dates and times in local time: {0}" -f (Get-MessageTraceTimeZoneText)) -ForegroundColor Cyan
                $start = Read-LocalMessageTraceDateTime -Prompt 'Start date and time (0 to cancel)'
                if ($script:MessageTraceWizardCancelled) { return $null }
                $end = Read-LocalMessageTraceDateTime -Prompt 'End date and time (0 to cancel)' -DefaultValue $now
                if ($script:MessageTraceWizardCancelled) { return $null }

                if ($end -le $start) {
                    Write-Warning 'The end time must be later than the start time.'
                    $selectionIsValid = $false
                    break
                }
                if ($end -gt $now.AddMinutes(5)) {
                    Write-Warning 'The end time cannot be in the future.'
                    $selectionIsValid = $false
                    break
                }
                if ($start -lt $now.AddDays(-90).AddMinutes(-5)) {
                    Write-Warning 'Message trace can search only the previous 90 days.'
                    $selectionIsValid = $false
                    break
                }
                if (($end - $start).TotalDays -gt 90) {
                    Write-Warning 'The selected period cannot exceed 90 days.'
                    $selectionIsValid = $false
                    break
                }

                $label = 'Custom'
                return [pscustomobject]@{
                    Label      = $label
                    StartLocal = [DateTime]::SpecifyKind($start, [DateTimeKind]::Local)
                    EndLocal   = [DateTime]::SpecifyKind($end, [DateTimeKind]::Local)
                    StartUtc   = ConvertTo-MessageTraceUtc -LocalDateTime $start
                    EndUtc     = ConvertTo-MessageTraceUtc -LocalDateTime $end
                }
            }
            default {
                Write-Warning 'Enter a number from 0 through 6.'
                $selectionIsValid = $false
            }
        }
        if (-not $selectionIsValid) { continue }

        return [pscustomobject]@{
            Label      = $label
            StartLocal = [DateTime]::SpecifyKind($start, [DateTimeKind]::Local)
            EndLocal   = [DateTime]::SpecifyKind($now, [DateTimeKind]::Local)
            StartUtc   = ConvertTo-MessageTraceUtc -LocalDateTime $start
            EndUtc     = ConvertTo-MessageTraceUtc -LocalDateTime $now
        }
    }
}
function Read-MessageTraceGuid {
    param([Parameter(Mandatory = $true)][string]$Prompt)

    while ($true) {
        $value = (Read-Host $Prompt).Trim()
        if ($value -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        if ($value -eq '0') { $script:MessageTraceWizardCancelled = $true; return '' }
        if (-not $value) {
            return ''
        }
        $parsedGuid = [Guid]::Empty
        if ([Guid]::TryParse($value, [ref]$parsedGuid)) {
            return $parsedGuid.ToString()
        }
        Write-Warning "'$value' is not a valid GUID."
    }
}
function Read-MessageTraceCriteria {
    param([Parameter(Mandatory = $true)][ValidateSet('Sender', 'Recipient', 'Between', 'MessageId', 'TraceId', 'Advanced')][string]$SearchType)

    $script:MessageTraceWizardCancelled = $false
    $sender = $null
    $recipient = $null
    $subjectFilter = $null
    $status = ''
    $messageId = ''
    $messageTraceId = ''
    $fromIp = ''
    $toIp = ''

    switch ($SearchType) {
        'Sender' {
            $sender = Read-MessageTraceAddress -Label 'Sender' -AllowSenderDomainFilter
        }
        'Recipient' {
            $recipient = Read-MessageTraceAddress -Label 'Recipient'
        }
        'Between' {
            $sender = Read-MessageTraceAddress -Label 'Sender' -AllowSenderDomainFilter
            if (-not $script:MessageTraceWizardCancelled) {
                $recipient = Read-MessageTraceAddress -Label 'Recipient'
            }
        }
        'MessageId' {
            $messageId = (Read-Host 'Full Internet Message-ID, including angle brackets when present (0 to cancel)').Trim()
            if ($messageId -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
            if ($messageId -eq '0') {
                $script:MessageTraceWizardCancelled = $true
            }
            elseif (-not $messageId) {
                Write-Warning 'The Internet Message-ID is required.'
                return $null
            }
        }
        'TraceId' {
            $messageTraceId = Read-MessageTraceGuid 'Exchange Message Trace ID GUID (0 to cancel)'
            if (-not $messageTraceId) { return $null }
        }
        'Advanced' {
            while ($true) {
                $sender = Read-MessageTraceAddress -Label 'Sender' -Optional -AllowSenderDomainFilter
                if ($script:MessageTraceWizardCancelled) { return $null }
                $recipient = Read-MessageTraceAddress -Label 'Recipient' -Optional
                if ($script:MessageTraceWizardCancelled) { return $null }
                $subjectFilter = Read-MessageTraceSubjectFilter
                if ($script:MessageTraceWizardCancelled) { return $null }
                $status = Read-MessageTraceStatus
                if ($script:MessageTraceWizardCancelled) { return $null }
                $messageId = (Read-Host 'Internet Message-ID (optional; Enter to skip)').Trim()
                if ($messageId -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
                if ($messageId -eq '0') { $script:MessageTraceWizardCancelled = $true; return $null }
                $messageTraceId = Read-MessageTraceGuid -Prompt 'Exchange Message Trace ID GUID (optional; Enter to skip)'
                if ($script:MessageTraceWizardCancelled) { return $null }
                $fromIp = Read-MessageTraceIpAddress -Label 'Source/From IP address'
                if ($script:MessageTraceWizardCancelled) { return $null }
                $toIp = Read-MessageTraceIpAddress -Label 'Destination/To IP address'
                if ($script:MessageTraceWizardCancelled) { return $null }

                $hasNarrowingFilter = $sender -or $recipient -or $subjectFilter -or $messageId -or $messageTraceId -or $fromIp -or $toIp
                if ($hasNarrowingFilter) {
                    break
                }
                Write-Warning 'Advanced trace requires at least one sender, recipient, subject, message ID, trace ID, or IP-address filter.'
            }
        }
    }

    if ($script:MessageTraceWizardCancelled) {
        return $null
    }

    $period = Read-MessageTracePeriod
    if (-not $period) {
        return $null
    }

    return [pscustomobject]@{
        SearchType        = $SearchType
        SenderAddress     = if ($sender) { $sender.Address } else { '' }
        SenderDisplayName = if ($sender) { $sender.DisplayName } else { '' }
        SenderFilterType  = if ($sender -and $sender.IsDomainFilter) { 'DomainWildcard' } elseif ($sender) { 'ExactAddress' } else { '' }
        RecipientAddress  = if ($recipient) { $recipient.Address } else { '' }
        RecipientDisplayName = if ($recipient) { $recipient.DisplayName } else { '' }
        Subject           = if ($subjectFilter) { $subjectFilter.Subject } else { '' }
        SubjectFilterType = if ($subjectFilter) { $subjectFilter.FilterType } else { '' }
        Status            = $status
        MessageId         = $messageId
        MessageTraceId    = $messageTraceId
        FromIP            = $fromIp
        ToIP              = $toIp
        PeriodLabel       = $period.Label
        StartLocal        = $period.StartLocal
        EndLocal          = $period.EndLocal
        StartUtc          = $period.StartUtc
        EndUtc            = $period.EndUtc
        LocalTimeZone     = Get-MessageTraceTimeZoneText
    }
}
function Show-MessageTraceCriteria {
    param([Parameter(Mandatory = $true)]$Criteria)

    Write-Host ''
    Write-Host 'Message trace request' -ForegroundColor Cyan
    Write-Host ''
    Write-Host ("Search type : {0}" -f $Criteria.SearchType)
    Write-Host ("Sender      : {0}" -f $(if ($Criteria.SenderAddress -and $Criteria.SenderFilterType -eq 'DomainWildcard') { '{0} (domain filter)' -f $Criteria.SenderAddress } elseif ($Criteria.SenderAddress) { $Criteria.SenderAddress } else { 'Any' }))
    Write-Host ("Recipient   : {0}" -f $(if ($Criteria.RecipientAddress) { $Criteria.RecipientAddress } else { 'Any' }))
    Write-Host ("Subject     : {0}" -f $(if ($Criteria.Subject) { '{0} ({1})' -f $Criteria.Subject, $Criteria.SubjectFilterType } else { 'Any' }))
    Write-Host ("Status      : {0}" -f $(if ($Criteria.Status) { $Criteria.Status } else { 'Any' }))
    Write-Host ("Message-ID  : {0}" -f $(if ($Criteria.MessageId) { $Criteria.MessageId } else { 'Any' }))
    Write-Host ("Trace ID    : {0}" -f $(if ($Criteria.MessageTraceId) { $Criteria.MessageTraceId } else { 'Any' }))
    Write-Host ("From IP     : {0}" -f $(if ($Criteria.FromIP) { $Criteria.FromIP } else { 'Any' }))
    Write-Host ("To IP       : {0}" -f $(if ($Criteria.ToIP) { $Criteria.ToIP } else { 'Any' }))
    Write-Host ("Period      : {0}" -f $Criteria.PeriodLabel)
    Write-Host ("From        : {0}" -f $Criteria.StartLocal.ToString('dd/MM/yyyy HH:mm:ss'))
    Write-Host ("To          : {0}" -f $Criteria.EndLocal.ToString('dd/MM/yyyy HH:mm:ss'))
    Write-Host ("Time zone   : {0}" -f $Criteria.LocalTimeZone)
}
function New-MessageTraceAuditTarget {
    param(
        [Parameter(Mandatory = $true)]$Criteria,
        [string]$Identity = ''
    )

    $targetIdentity = $Identity
    if (-not $targetIdentity) {
        $targetIdentity = '{0}->{1}' -f $(if ($Criteria.SenderAddress) { $Criteria.SenderAddress } else { '*' }), $(if ($Criteria.RecipientAddress) { $Criteria.RecipientAddress } else { '*' })
    }

    return [pscustomobject]@{
        Type        = 'MessageTrace'
        DisplayName = $Criteria.SearchType
        Identity    = $targetIdentity
        ObjectId    = ''
        SearchText  = ''
    }
}
function Get-MessageTraceCriteriaDetails {
    param(
        [Parameter(Mandatory = $true)]$Criteria,
        [int]$ResultCount = -1,
        [int]$QueryCount = -1,
        $Complete = $null
    )

    $parts = @(
        ('SearchType={0}' -f $Criteria.SearchType),
        ('Sender={0}' -f $Criteria.SenderAddress),
        ('SenderFilterType={0}' -f $Criteria.SenderFilterType),
        ('Recipient={0}' -f $Criteria.RecipientAddress),
        ('Subject={0}' -f $Criteria.Subject),
        ('SubjectFilterType={0}' -f $Criteria.SubjectFilterType),
        ('Status={0}' -f $Criteria.Status),
        ('MessageId={0}' -f $Criteria.MessageId),
        ('MessageTraceId={0}' -f $Criteria.MessageTraceId),
        ('FromIP={0}' -f $Criteria.FromIP),
        ('ToIP={0}' -f $Criteria.ToIP),
        ('Period={0}' -f $Criteria.PeriodLabel),
        ('StartLocal={0}' -f $Criteria.StartLocal.ToString('yyyy-MM-dd HH:mm:ss zzz')),
        ('EndLocal={0}' -f $Criteria.EndLocal.ToString('yyyy-MM-dd HH:mm:ss zzz')),
        ('TimeZone={0}' -f $Criteria.LocalTimeZone)
    )
    if ($ResultCount -ge 0) { $parts += ('ResultCount={0}' -f $ResultCount) }
    if ($QueryCount -ge 0) { $parts += ('QueryCount={0}' -f $QueryCount) }
    if ($null -ne $Complete) { $parts += ('Complete={0}' -f ([bool]$Complete)) }
    return ($parts -join '; ')
}
function Wait-MessageTraceRequestSlot {
    while ($true) {
        $nowUtc = [DateTime]::UtcNow
        for ($index = $script:MessageTraceRequestTimes.Count - 1; $index -ge 0; $index--) {
            $requestTime = [datetime]$script:MessageTraceRequestTimes[$index]
            if (($nowUtc - $requestTime).TotalSeconds -ge 300) {
                $script:MessageTraceRequestTimes.RemoveAt($index)
            }
        }

        if ($script:MessageTraceRequestTimes.Count -lt 90) {
            [void]$script:MessageTraceRequestTimes.Add($nowUtc)
            return
        }

        $oldestRequest = [datetime]$script:MessageTraceRequestTimes[0]
        $waitSeconds = [Math]::Max(1, [Math]::Ceiling(301 - ($nowUtc - $oldestRequest).TotalSeconds))
        Write-Warning ("Approaching the Exchange message-trace request limit. Waiting {0} second(s) before continuing." -f $waitSeconds)
        Start-Sleep -Seconds $waitSeconds
    }
}
function New-MessageTraceWindows {
    param(
        [Parameter(Mandatory = $true)][datetime]$StartUtc,
        [Parameter(Mandatory = $true)][datetime]$EndUtc
    )

    $windows = New-Object System.Collections.ArrayList
    $windowStart = $StartUtc
    while ($windowStart -lt $EndUtc) {
        $windowEnd = $windowStart.AddDays(10)
        if ($windowEnd -gt $EndUtc) {
            $windowEnd = $EndUtc
        }
        [void]$windows.Add([pscustomobject]@{
            StartUtc = $windowStart
            EndUtc   = $windowEnd
        })
        $windowStart = $windowEnd
    }

    $orderedWindows = @($windows.ToArray())
    [Array]::Reverse($orderedWindows)
    return $orderedWindows
}
function Get-MessageTraceResultKey {
    param([Parameter(Mandatory = $true)]$Trace)

    $traceId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'MessageTraceId')
    $messageId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'MessageId')
    $recipient = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'RecipientAddress')
    $sender = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'SenderAddress')
    $status = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'Status')
    $receivedUtc = Get-MessageTraceReceivedUtc -Trace $Trace
    return ('{0}|{1}|{2}|{3}|{4}|{5}' -f $traceId, $messageId, $sender, $recipient, $status, $receivedUtc.Ticks).ToLowerInvariant()
}
function Invoke-MessageTraceSearch {
    param([Parameter(Mandatory = $true)]$Criteria)

    $resultMap = @{}
    $windowMap = @{}
    $queryCount = 0
    $complete = $true
    $incompleteReason = ''
    $windows = @(New-MessageTraceWindows -StartUtc $Criteria.StartUtc -EndUtc $Criteria.EndUtc)

    Write-Host ''
    if ($windows.Count -gt 1) {
        Write-Host ("Searching {0} Exchange trace intervals and combining the results..." -f $windows.Count) -ForegroundColor Cyan
    }
    else {
        Write-Host 'Searching Exchange Online message trace...' -ForegroundColor Cyan
    }

    foreach ($window in $windows) {
        $queryEndUtc = $window.EndUtc
        $startingRecipientAddress = ''
        $previousContinuationKey = ''

        while ($true) {
            $queryParameters = @{
                StartDate   = $window.StartUtc
                EndDate     = $queryEndUtc
                ResultSize  = 5000
                ErrorAction = 'Stop'
            }
            if ($startingRecipientAddress) { $queryParameters['StartingRecipientAddress'] = $startingRecipientAddress }
            if ($Criteria.SenderAddress) { $queryParameters['SenderAddress'] = $Criteria.SenderAddress }
            if ($Criteria.RecipientAddress) { $queryParameters['RecipientAddress'] = $Criteria.RecipientAddress }
            if ($Criteria.Subject) {
                $queryParameters['Subject'] = $Criteria.Subject
                $queryParameters['SubjectFilterType'] = $Criteria.SubjectFilterType
            }
            if ($Criteria.Status) { $queryParameters['Status'] = $Criteria.Status }
            if ($Criteria.MessageId) { $queryParameters['MessageId'] = $Criteria.MessageId }
            if ($Criteria.MessageTraceId) { $queryParameters['MessageTraceId'] = [Guid]$Criteria.MessageTraceId }
            if ($Criteria.FromIP) { $queryParameters['FromIP'] = $Criteria.FromIP }
            if ($Criteria.ToIP) { $queryParameters['ToIP'] = $Criteria.ToIP }

            $attempts = @{ Count = 0 }
            $rawBatch = @(Invoke-ReadWithRetry -Operation 'Search Exchange Online message trace' -ScriptBlock {
                Wait-MessageTraceRequestSlot
                $attempts.Count++
                Get-MessageTraceV2 @queryParameters
            })
            $queryCount += $attempts.Count
            # Exchange can return a null pipeline item when a query has no
            # matching messages. Windows PowerShell 5.1 preserves that item in
            # some nested array-return paths, so normalize it before processing.
            $batch = @($rawBatch | Where-Object { $null -ne $_ })

            foreach ($trace in $batch) {
                if ($null -eq $trace) { continue }
                $key = Get-MessageTraceResultKey -Trace $trace
                $received = Get-MessageTraceReceivedUtc -Trace $trace
                # Windows are visited newest first. Keep the first *containing* query interval,
                # even if the first projection itself was returned outside the requested bounds.
                if (-not $windowMap.ContainsKey($key) -and $received -ne [datetime]::MinValue -and
                    $received -ge $window.StartUtc -and $received -le $queryEndUtc -and $queryEndUtc -gt $window.StartUtc) {
                    $windowMap[$key] = [pscustomobject]@{ StartUtc = $window.StartUtc; EndUtc = $queryEndUtc }
                }
                if (-not $resultMap.ContainsKey($key)) {
                    $resultMap[$key] = $trace
                    if ($resultMap.Count -ge $script:MessageTraceResultLimit) {
                        $complete = $false
                        $incompleteReason = "The configured safety limit of $($script:MessageTraceResultLimit) results was reached. Narrow the addresses, subject, status, or time range for a complete report."
                        break
                    }
                }
            }

            if (-not $complete) {
                break
            }
            if ($batch.Count -lt 5000) {
                break
            }

            $lastTrace = $batch[$batch.Count - 1]
            $nextEndUtc = Get-MessageTraceReceivedUtc -Trace $lastTrace
            $nextStartingRecipient = ConvertTo-PlainString (Get-SafeProperty -InputObject $lastTrace -Name 'RecipientAddress')
            if ($nextEndUtc -eq [DateTime]::MinValue -or -not $nextStartingRecipient) {
                $complete = $false
                $incompleteReason = 'Exchange returned a full result page without the continuation values required to retrieve the next page. Narrow the search and try again.'
                break
            }
            if ($nextEndUtc -le $window.StartUtc) {
                $complete = $false
                $incompleteReason = 'A full trace page reached the start boundary without a usable continuation interval.'
                break
            }

            $continuationKey = ('{0:o}|{1}' -f $nextEndUtc, $nextStartingRecipient).ToLowerInvariant()
            if ($continuationKey -eq $previousContinuationKey) {
                $complete = $false
                $incompleteReason = 'Exchange repeated the same message-trace continuation position. The search stopped to prevent an endless loop; narrow the search and try again.'
                break
            }

            $previousContinuationKey = $continuationKey
            $queryEndUtc = $nextEndUtc
            $startingRecipientAddress = $nextStartingRecipient
        }

        if (-not $complete) {
            break
        }
    }

    $sortedResults = @()
    if ($resultMap.Count -gt 0) {
        $sortedResults = @($resultMap.Values | Where-Object { $null -ne $_ } | Sort-Object `
            @{ Expression = { Get-MessageTraceReceivedUtc -Trace $_ } }, `
            @{ Expression = { ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'RecipientAddress') } })
    }

    return [pscustomobject]@{
        Results          = $sortedResults
        Complete         = $complete
        IncompleteReason = $incompleteReason
        QueryCount       = $queryCount
        SearchId         = [guid]::NewGuid().ToString()
        WindowsByResult  = $windowMap
    }
}
function Get-MessageTraceDetailEvents {
    param([Parameter(Mandatory = $true)]$Trace, [Parameter(Mandatory = $true)]$SearchResult)

    $messageTraceId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'MessageTraceId')
    $recipientAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'RecipientAddress')
    if (-not $messageTraceId -or -not $recipientAddress) {
        throw 'The selected result does not contain the Message Trace ID and recipient address required for detailed tracing.'
    }

    $window = $SearchResult.WindowsByResult[(Get-MessageTraceResultKey -Trace $Trace)]
    $received = Get-MessageTraceReceivedUtc -Trace $Trace
    if (-not $window -or $received -eq [datetime]::MinValue -or $received -lt $window.StartUtc -or
        $received -gt $window.EndUtc -or $window.EndUtc -le $window.StartUtc -or
        ($window.EndUtc - $window.StartUtc).TotalDays -gt 10) {
        throw 'No valid containing search interval was retained for this trace. Run a new trace with explicit dates.'
    }
    $command = Get-Command Get-MessageTraceDetailV2 -ErrorAction SilentlyContinue
    if (-not $command -or -not $command.Parameters -or -not $command.Parameters.ContainsKey('StartDate') -or
        -not $command.Parameters.ContainsKey('EndDate')) {
        throw 'This session does not expose Message Trace V2 detail with StartDate and EndDate; check access and update the Exchange module. The default interval will not be used.'
    }
    $details = @(Invoke-ReadWithRetry -Operation 'Read detailed Exchange message trace' -ScriptBlock {
        Wait-MessageTraceRequestSlot
        Get-MessageTraceDetailV2 -MessageTraceId ([Guid]$messageTraceId) -RecipientAddress $recipientAddress `
            -StartDate $window.StartUtc -EndDate $window.EndUtc -ErrorAction Stop
    })

    return @($details | Where-Object { $null -ne $_ } | Sort-Object @{ Expression = { Get-MessageTraceDetailUtc $_ } })
}
function Get-MessageTraceDetailKey {
    param($Trace, $SearchResult)
    $id = ConvertTo-PlainString (Get-SafeProperty $Trace 'MessageTraceId')
    $recipient = ConvertTo-PlainString (Get-SafeProperty $Trace 'RecipientAddress')
    if (-not $id -or -not $recipient) { return "$($SearchResult.SearchId)|$(Get-MessageTraceResultKey $Trace)" }
    return ("{0}|{1}|{2}" -f $SearchResult.SearchId, $id, $recipient.Trim()).ToLowerInvariant()
}
function Get-CachedMessageTraceDetail {
    param($Trace, $SearchResult, [hashtable]$DetailCache, [switch]$RetryFailed)

    $key = Get-MessageTraceDetailKey $Trace $SearchResult
    if ($DetailCache.ContainsKey($key) -and (-not $RetryFailed -or $DetailCache[$key].Status -ne 'Failed')) {
        return $DetailCache[$key]
    }
    try {
        $events = @(Get-MessageTraceDetailEvents -Trace $Trace -SearchResult $SearchResult)
        $status = if ($events.Count) { 'Retrieved' } else { 'NoEvents' }
        $entry = [pscustomobject]@{ Status = $status; Events = $events; Error = ''; ObservedAtUtc = [datetime]::UtcNow }
    }
    catch {
        $entry = [pscustomobject]@{ Status = 'Failed'; Events = @(); Error = Protect-EvidenceError (Get-ExceptionText $_); ObservedAtUtc = [datetime]::UtcNow }
    }
    $DetailCache[$key] = $entry
    return $entry
}
function Get-MessageTraceDetailUtc {
    param([Parameter(Mandatory = $true)]$Detail)

    return (ConvertFrom-ExchangeTraceTimestamp (Get-SafeProperty $Detail 'Date'))
}
function Get-MessageTraceStatusColor {
    param([string]$Status)

    switch -Regex ($Status) {
        '^(?i)Delivered$' { return 'Green' }
        '^(?i)Failed$' { return 'Red' }
        '^(?i)(Pending|GettingStatus)$' { return 'Yellow' }
        '^(?i)(FilteredAsSpam|Quarantined)$' { return 'Magenta' }
        '^(?i)Expanded$' { return 'Cyan' }
        default { return 'Gray' }
    }
}
function Get-MessageTraceEventDescription {
    param([string]$Event)

    switch -Regex ($Event) {
        '^(?i)RECEIVE$' { return 'The message was received by the service.' }
        '^(?i)SEND$' { return 'The message was sent by the service.' }
        '^(?i)DELIVER$' { return 'The message was delivered to a mailbox.' }
        '^(?i)FAIL$' { return 'Message delivery failed.' }
        '^(?i)DEFER$' { return 'Delivery was postponed and might be retried.' }
        '^(?i)EXPAND$' { return 'A distribution group was expanded.' }
        '^(?i)TRANSFER$' { return 'Recipients were transferred to another message-processing path.' }
        default { return '' }
    }
}
function Show-MessageTraceDetail {
    param(
        [Parameter(Mandatory = $true)]$Trace,
        [Parameter(Mandatory = $true)]$Criteria,
        [Parameter(Mandatory = $true)]$SearchResult,
        [Parameter(Mandatory = $true)][hashtable]$DetailCache
    )

    $messageTraceId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'MessageTraceId')
    $auditTarget = New-MessageTraceAuditTarget -Criteria $Criteria -Identity $messageTraceId

    $entry = Get-CachedMessageTraceDetail -Trace $Trace -SearchResult $SearchResult -DetailCache $DetailCache -RetryFailed
    if ($entry.Status -eq 'Failed') {
        Write-AuditRecord -Action 'ViewMessageTraceDetail' -Target $auditTarget -Result 'Failed' -Verified $false -Details 'Scope=SelectedRecipient' -ErrorMessage $entry.Error
        Write-Warning $entry.Error
        return
    }
    $details = @($entry.Events)

    $receivedUtc = Get-MessageTraceReceivedUtc -Trace $Trace
    $status = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'Status')
    Write-Host ''
    Write-Host 'Message details' -ForegroundColor Cyan
    Write-Host ''
    Write-Host ("Received time : {0}" -f (Format-MessageTraceLocalTime -UtcDateTime $receivedUtc))
    Write-Host ("Time zone     : {0}" -f $Criteria.LocalTimeZone)
    Write-Host ("Sender        : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'SenderAddress')))
    Write-Host ("Recipient     : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'RecipientAddress')))
    Write-Host ("Subject       : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'Subject')))
    Write-Host ("Status        : {0}" -f $status) -ForegroundColor (Get-MessageTraceStatusColor -Status $status)
    Write-Host ("Message-ID    : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'MessageId')))
    Write-Host ("Trace ID      : {0}" -f $messageTraceId)
    Write-Host ''
    Write-Host 'Delivery events' -ForegroundColor Cyan

    if ($details.Count -eq 0) {
        Write-Host 'No detailed delivery events were returned for this message and recipient.' -ForegroundColor Yellow
    }
    else {
        foreach ($detail in $details) {
            $eventUtc = Get-MessageTraceDetailUtc -Detail $detail
            $event = ConvertTo-PlainString (Get-SafeProperty -InputObject $detail -Name 'Event')
            $eventColor = switch -Regex ($event) {
                '^(?i)(FAIL)$' { 'Red'; break }
                '^(?i)(DEFER)$' { 'Yellow'; break }
                '^(?i)(DELIVER)$' { 'Green'; break }
                '^(?i)(EXPAND|TRANSFER)$' { 'Cyan'; break }
                default { 'Gray' }
            }
            Write-Host ''
            Write-Host ("{0}  {1}" -f (Format-MessageTraceLocalTime -UtcDateTime $eventUtc), $event) -ForegroundColor $eventColor

            $eventDescription = Get-MessageTraceEventDescription -Event $event
            $action = ConvertTo-PlainString (Get-SafeProperty -InputObject $detail -Name 'Action')
            $detailText = ConvertTo-PlainString (Get-SafeProperty -InputObject $detail -Name 'Detail')
            $data = ConvertTo-PlainString (Get-SafeProperty -InputObject $detail -Name 'Data')
            if ($eventDescription) { Write-Host $eventDescription }
            if ($action) { Write-Host ("Action : {0}" -f $action) }
            if ($detailText) { Write-Host ("Detail : {0}" -f $detailText) }
            if ($data -and $data -ne $detailText) { Write-Host ("Data   : {0}" -f $data) }
        }
    }

    Write-AuditRecord -Action 'ViewMessageTraceDetail' -Target $auditTarget -Result 'Success' -Verified $true -Details ("{0}; EventCount={1}" -f (Get-MessageTraceCriteriaDetails -Criteria $Criteria), $details.Count)
    Read-Host 'Press Enter to return to the trace results' | Out-Null
}
function Get-UniqueMessageTraceExportPath {
    param([Parameter(Mandatory = $true)][string]$BaseName)

    Initialize-OutputDirectories
    $path = Join-Path $script:ExportDirectory ('{0}-{1}.csv' -f $BaseName, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $suffix = 1
    while (Test-Path -LiteralPath $path) {
        $path = Join-Path $script:ExportDirectory ('{0}-{1}-{2}.csv' -f $BaseName, (Get-Date -Format 'yyyyMMdd-HHmmss'), $suffix)
        $suffix++
    }
    return $path
}
function Protect-EvidenceError {
    param([string]$Text)
    $clean = $Text -replace '(?i)\b(Bearer|Basic|Negotiate)\s+\S+', '$1 [redacted]' `
        -replace '(?i)(\b(?:access_token|refresh_token|id_token|client_secret|password|authorization|cookie|sig)\b["'']?\s*[:=]\s*)(?:"[^"]*"|''[^'']*''|[^\s,;&]+)', '$1[redacted]' `
        -replace '[\x00-\x1f\x7f]+', ' '
    return $clean.Substring(0, [Math]::Min($clean.Length, 500))
}
function Export-ToolkitEvidenceCsv {
    param([string]$LiteralPath, [string[]]$Columns, [AllowEmptyCollection()][object[]]$Rows = @())
    $data = @($Rows | Where-Object { $null -ne $_ })
    if ($data.Count) {
        $data | Select-Object -Property $Columns | Export-Csv -LiteralPath $LiteralPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    }
    else {
        ('"' + ($Columns -join '","') + '"') | Set-Content -LiteralPath $LiteralPath -Encoding UTF8 -ErrorAction Stop
    }
}
function Get-ToolkitLedgerColumns {
    return @('SchemaVersion','Service','TenantKey','ToolVersion','BatchId','TicketRef','RowNumber','CorrelationId','Operation','Step',
        'TargetId','TargetIdentity','SubjectId','SubjectIdentity','Previous','Requested','Observed','WriteAccepted','Verified','Result','Reason','ObservedAtUtc')
}
function Test-ToolkitGuid {
    param([string]$Value)
    $id = [guid]::Empty
    return ([guid]::TryParseExact($Value, 'D', [ref]$id) -and $id -ne [guid]::Empty)
}
function Get-ToolkitTenantKey {
    if (-not (Test-ToolkitGuid $script:ExchangeTenantId)) { throw 'The connected Exchange tenant ID is not verified. Reconnect in a fresh window before applying or rechecking a batch.' }
    return $script:ExchangeTenantId.ToLowerInvariant()
}
function New-ToolkitBatch {
    $tenantKey = Get-ToolkitTenantKey
    $ticket = (Read-Host 'Optional ticket reference (Enter to skip; 0 to cancel)').Trim()
    if ($ticket -eq '0') { return }
    if ($ticket -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
    if ($ticket -and $ticket -notmatch '^[A-Za-z0-9][A-Za-z0-9._/-]{0,39}$') { throw 'Ticket reference must be 1–40 letters, digits, dots, underscores, slashes or dashes.' }
    return @{ Id = [guid]::NewGuid().ToString(); Ticket = $ticket; TenantKey = $tenantKey; Rows = New-Object System.Collections.Generic.List[object] }
}
function ConvertTo-ToolkitLedgerValue {
    param($Value)
    if ($null -eq $Value) { return 'null' }
    return (ConvertTo-Json -InputObject $Value -Compress -Depth 4)
}
function ConvertFrom-ToolkitLedgerValue {
    param([string]$Value)
    # Wrap scalars for Windows PowerShell 5.1 and require the exact canonical encoding.
    $parsed = ConvertFrom-Json -InputObject ('{"value":' + $Value + '}') -ErrorAction Stop
    if ((ConvertTo-ToolkitLedgerValue $parsed.value) -cne $Value) { throw 'Noncanonical state value.' }
    return $parsed.value
}
function Add-ToolkitBatchStep {
    param($Batch, [int]$RowNumber, [string]$Operation, [string]$Step, $Target, $Subject, $Outcome, [string]$AuditAction, [string]$Extra = '')
    $record = [pscustomobject][ordered]@{
        SchemaVersion = '1'; Service = $script:CurrentService; TenantKey = $Batch.TenantKey; ToolVersion = $script:ToolVersion
        BatchId = $Batch.Id; TicketRef = $Batch.Ticket; RowNumber = $RowNumber; CorrelationId = $Outcome.CorrelationId
        Operation = $Operation; Step = $Step; TargetId = Get-SafeProperty $Target 'ObjectId'; TargetIdentity = $Target.Identity
        SubjectId = Get-SafeProperty $Subject 'ObjectId'; SubjectIdentity = Get-SafeProperty $Subject 'Identity'
        Previous = ConvertTo-ToolkitLedgerValue $Outcome.Previous; Requested = ConvertTo-ToolkitLedgerValue $Outcome.Requested
        Observed = ConvertTo-ToolkitLedgerValue $Outcome.Observed; WriteAccepted = $Outcome.WriteAccepted; Verified = $Outcome.Verified
        Result = $Outcome.Result; Reason = Protect-EvidenceError $Outcome.Reason; ObservedAtUtc = ([datetimeoffset]$Outcome.ObservedAtUtc).ToString('o')
    }
    $Batch.Rows.Add($record)
    $details = "BatchId=$($Batch.Id);RowNumber=$RowNumber;Step=$Step"
    if ($Batch.Ticket) { $details += ";TicketRef=$($Batch.Ticket)" }
    if ($Extra) { $details += ";$Extra" }
    try {
        Write-AuditRecord -Action $AuditAction -Target $Target -Subject $Subject -Permission $Step -PreviousState $Outcome.Previous `
            -RequestedState $Outcome.Requested -Result $Outcome.Result -Verified $Outcome.Verified -CorrelationId $Outcome.CorrelationId `
            -Details $details -ErrorMessage $record.Reason
    }
    catch { Write-Warning ('Audit append failed; the tenant outcome is unchanged: ' + (Protect-EvidenceError (Get-ExceptionText $_))) }
}
function Export-ToolkitBatch {
    param($Batch)
    try {
        $path = Get-UniqueMessageTraceExportPath "Batch-Steps-v1-$($Batch.Id)"
        Export-ToolkitEvidenceCsv -LiteralPath $path -Columns (Get-ToolkitLedgerColumns) -Rows $Batch.Rows.ToArray()
        Write-Host ("Batch step ledger: {0}" -f $path)
    }
    catch { Write-Warning ('Step-ledger export failed; the tenant outcome is unchanged: ' + (Protect-EvidenceError (Get-ExceptionText $_))) }
}
function Import-ToolkitBatchLedger {
    param([string]$Path)
    $tenant = Get-ToolkitTenantKey
    $columns = @(Get-ToolkitLedgerColumns)
    $lines = @(Get-Content -LiteralPath $Path -Encoding UTF8 -ErrorAction Stop)
    if ($lines.Count -lt 2 -or $lines[0] -cne ('"' + ($columns -join '","') + '"')) {
        throw 'Use a Batch-Steps-v1 ledger exported by this toolkit, not an input, preview, summary or legacy CSV.'
    }
    $csvField = '(?:"(?:[^"\r\n]|"")*")?'
    $shape = '^{0}(?:,{0}){{{1}}}$' -f $csvField, ($columns.Count - 1)
    for ($i = 1; $i -lt $lines.Count; $i++) {
        if ($lines[$i] -cnotmatch $shape) { throw "Malformed step-ledger CSV record at physical line $($i + 1)." }
    }
    $rows = @($lines | ConvertFrom-Csv)
    $batchId = $rows[0].BatchId
    $correlations = @{}; $steps = @{}; $rowKeys = @{}
    foreach ($row in $rows) {
        [int]$number = 0
        [datetimeoffset]$timestamp = [datetimeoffset]::MinValue
        if ($row.SchemaVersion -cne '1' -or $row.Service -cne $script:CurrentService -or $row.TenantKey -cne $tenant -or
            $row.BatchId -cne $batchId -or -not (Test-ToolkitGuid $batchId) -or -not (Test-ToolkitGuid $row.CorrelationId) -or
            $correlations.ContainsKey($row.CorrelationId) -or -not [int]::TryParse($row.RowNumber, [ref]$number) -or $number -lt 2 -or
            -not $row.ToolVersion -or $row.TicketRef -cne $rows[0].TicketRef -or $row.Operation -cne $rows[0].Operation -or
            ($row.TicketRef -and $row.TicketRef -notmatch '^[A-Za-z0-9][A-Za-z0-9._/-]{0,39}$') -or
            -not [datetimeoffset]::TryParseExact($row.ObservedAtUtc, 'o', [Globalization.CultureInfo]::InvariantCulture,
                [Globalization.DateTimeStyles]::None, [ref]$timestamp) -or $timestamp.Offset.Ticks -ne 0 -or
            $row.Result -cnotin @('NoChange','Success','SuccessAfterVerification','PendingPropagation','VerificationFailed','Failed','NotAttempted','Cancelled') -or
            $row.Verified -cnotin @('True','False') -or $row.WriteAccepted -cnotin @('','True','False') -or
            (($row.Verified -ceq 'True') -ne ($row.Result -cin @('NoChange','Success','SuccessAfterVerification')))) {
            throw 'Invalid or mixed step ledger: check schema, service, connected tenant, batch ID, correlation, row and outcome fields.'
        }
        $stepKey = "$number|$($row.Step)"
        $rowKey = "$($row.TargetId)|$($row.TargetIdentity)|$($row.SubjectId)|$($row.SubjectIdentity)"
        if ($steps.ContainsKey($stepKey) -or ($rowKeys.ContainsKey($number) -and $rowKeys[$number] -cne $rowKey)) { throw 'Duplicate step or inconsistent target in one source row.' }
        $correlations[$row.CorrelationId] = $true; $steps[$stepKey] = $true; $rowKeys[$number] = $rowKey
        try {
            $requested = ConvertFrom-ToolkitLedgerValue $row.Requested
            $previous = ConvertFrom-ToolkitLedgerValue $row.Previous
            $observed = ConvertFrom-ToolkitLedgerValue $row.Observed
            Assert-ToolkitLedgerStep -Row $row -Requested $requested -Previous $previous -Observed $observed
        }
        catch { throw ("Invalid step or recorded value at source row {0}: {1}" -f $number, (Protect-EvidenceError (Get-ExceptionText $_))) }
        $row | Add-Member NoteProperty RequestedValue $requested
    }
    return $rows
}
function Invoke-ToolkitBatchRecheck {
    param([string]$Path, [switch]$IncludeVerified)
    $original = @(Import-ToolkitBatchLedger $Path)
    $steps = @($original | Where-Object { $IncludeVerified -or $_.Verified -eq 'False' })
    $cache = @{}
    $rows = @(foreach ($step in $steps) {
        $value = $null; $reason = ''
        try {
            $live = Get-ToolkitLiveBatchState -Row $step -Cache $cache
            $value = $live.Value
            $reason = $live.Reason
            $status = if ($live.Status) { $live.Status }
                elseif ((ConvertTo-ToolkitLedgerValue $value) -ieq $step.Requested) { 'NowMatches' }
                else { 'StillDifferent' }
        }
        catch { $status = 'Unavailable'; $reason = Get-ExceptionText $_ }
        [pscustomobject][ordered]@{
            BatchId = $step.BatchId; Service = $step.Service; TenantKey = $step.TenantKey; RowNumber = $step.RowNumber
            CorrelationId = $step.CorrelationId; Operation = $step.Operation; Step = $step.Step; TargetIdentity = $step.TargetIdentity
            SubjectIdentity = $step.SubjectIdentity; Requested = $step.Requested; OriginalResult = $step.Result
            CurrentObserved = ConvertTo-ToolkitLedgerValue $value; RecheckStatus = $status
            Reason = Protect-EvidenceError $reason; ObservedAtUtc = [datetime]::UtcNow.ToString('o')
            ObservedAtLocal = [datetimeoffset]::Now.ToString('yyyy-MM-dd HH:mm:ss zzz')
        }
    })
    $outPath = Get-UniqueMessageTraceExportPath "Batch-Recheck-$($original[0].BatchId)"
    Export-ToolkitEvidenceCsv -LiteralPath $outPath -Rows $rows -Columns @('BatchId','Service','TenantKey','RowNumber','CorrelationId',
        'Operation','Step','TargetIdentity','SubjectIdentity','Requested','OriginalResult','CurrentObserved','RecheckStatus','Reason','ObservedAtUtc','ObservedAtLocal')
    $rows | Format-Table RowNumber, Step, OriginalResult, CurrentObserved, RecheckStatus, Reason -Wrap | Out-Host
    Write-Host ("Rechecked {0} of {1} step(s). Current state does not establish the cause of the change. New report: {2}" -f $rows.Count,$original.Count,$outPath)
    return $outPath
}
function Invoke-ToolkitBatchRecheckMenu {
    $path = Read-BulkCsvPath -Purpose 'recheck an existing Batch-Steps-v1 ledger (read-only)'
    if (-not $path) { return }
    $all = Confirm-Action -Prompt 'Include previously verified steps? No means unresolved steps only' -Default No
    Invoke-ToolkitBatchRecheck -Path $path -IncludeVerified:$all | Out-Null
}
function Assert-ToolkitLedgerStep {
    param($Row, $Requested, $Previous, $Observed)
    $allowed = switch -CaseSensitive ($Row.Operation) {
        'ExchangeGroupMembers' { @('Member') }
        'ExchangeGroupOwners' { @('Owner') }
        'ExchangeMailboxDelegates' { @('FullAccess','SendAs','SendOnBehalf') }
    }
    if ($Row.Step -cnotin $allowed) { throw 'Unknown Exchange operation/step pair.' }
    foreach ($identity in @($Row.TargetIdentity,$Row.SubjectIdentity)) {
        if (-not (Test-MessageTraceSmtpAddress $identity) -and -not (Test-ToolkitGuid $identity)) { throw 'Expected a complete SMTP identity or object GUID.' }
    }
    foreach ($id in @($Row.TargetId,$Row.SubjectId)) {
        if ($id -and -not (Test-ToolkitGuid $id)) { throw 'Object IDs must be GUIDs when present.' }
    }
    if ($Requested -cnotin @('Present','Absent')) { throw 'Expected Present or Absent.' }
    foreach ($state in @($Previous,$Observed)) {
        if ($null -ne $state -and $state -cnotin @('Present','Absent')) { throw 'Invalid observation state.' }
    }
}
function Resolve-ExchangeBatchIdentity {
    param([string]$Identity,[string]$Id,[hashtable]$Cache)
    $key = "$Identity|$Id"
    if (-not $Cache.ContainsKey($key)) {
        $recipient = Get-ExactExchangeRecipient -Identity $Identity -Live -ThrowIfAmbiguous
        if (-not $recipient -and $Id -and $Identity -ine $Id) { $recipient = Get-ExactExchangeRecipient -Identity $Id -Live -ThrowIfAmbiguous }
        if (-not $recipient) { throw 'A unique live Exchange recipient was not found.' }
        $live = ConvertTo-TargetFromExchangeRecipient $recipient -ReadOnly
        if ($Id -and -not $live.ObjectId) { throw 'The expected stable ID was not exposed by the live read.' }
        $Cache[$key] = @{ Target = $live; Mismatch = ($Id -and $live.ObjectId -ine $Id) }
    }
    return $Cache[$key]
}
function Get-ToolkitLiveBatchState {
    param($Row,[hashtable]$Cache)
    $target = Resolve-ExchangeBatchIdentity $Row.TargetIdentity $Row.TargetId $Cache
    if ($target.Mismatch) { return @{ Value = $null; Status = 'IdentityMismatch'; Reason = 'The target is now a different object.' } }
    $subject = Resolve-ExchangeBatchIdentity $Row.SubjectIdentity $Row.SubjectId $Cache
    if ($subject.Mismatch) { return @{ Value = $null; Status = 'IdentityMismatch'; Reason = 'The principal is now a different object.' } }
    $types = if ($Row.Operation -eq 'ExchangeMailboxDelegates') { @('SharedMailbox','UserMailbox') } else { @('MailUniversalDistributionGroup','MailUniversalSecurityGroup') }
    if ($target.Target.Type -notin $types) { return @{ Value = $null; Status = 'IdentityMismatch'; Reason = 'The live target type is incompatible with the original step.' } }
    $present = Invoke-ReadWithRetry -Operation 'Read prior Exchange assignment' -ScriptBlock {
        if ($Row.Operation -eq 'ExchangeMailboxDelegates') {
            $states = Get-TargetedMailboxPermissionStates -Target $target.Target -Subject $subject.Target -Permissions @($Row.Step) -StrictRead
            $states[$Row.Step]
        }
        elseif ($Row.Step -eq 'Owner') {
            @(Get-ExchangeGroupOwners -Target $target.Target -LivePrincipals -LiveCache $Cache | Where-Object { Test-ExchangeRecipientMatch $subject.Target $_ }).Count -gt 0
        }
        else { Test-AssignmentState -Target $target.Target -Subject $subject.Target -Permission $Row.Step }
    }
    return @{ Value = $(if ($present -eq $true) { 'Present' } else { 'Absent' }); Status = ''; Reason = $(if ($Row.Step -eq 'FullAccess') { 'Direct Full Access only; AutoMapping not checked.' } else { '' }) }
}
function ConvertTo-MessageTraceSummaryExportRow {
    param(
        [Parameter(Mandatory = $true)]$Trace,
        [Parameter(Mandatory = $true)]$Criteria,
        [Parameter(Mandatory = $true)][bool]$SearchComplete
    )

    $receivedUtc = Get-MessageTraceReceivedUtc -Trace $Trace
    $receivedLocal = if ($receivedUtc -eq [DateTime]::MinValue) { $null } else { ConvertFrom-MessageTraceUtc -UtcDateTime $receivedUtc }
    return [pscustomobject][ordered]@{
        ReceivedLocal      = if ($receivedLocal) { $receivedLocal.ToString('yyyy-MM-dd HH:mm:ss zzz') } else { '' }
        ReceivedUtc        = if ($receivedUtc -ne [DateTime]::MinValue) { $receivedUtc.ToString('yyyy-MM-dd HH:mm:ssZ') } else { '' }
        LocalTimeZone      = $Criteria.LocalTimeZone
        SenderAddress      = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'SenderAddress')
        RecipientAddress   = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'RecipientAddress')
        Subject            = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'Subject')
        Status             = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'Status')
        MessageId          = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'MessageId')
        MessageTraceId     = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'MessageTraceId')
        FromIP             = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'FromIP')
        ToIP               = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'ToIP')
        SizeBytes          = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'Size')
        SearchComplete     = $SearchComplete
        SearchType         = $Criteria.SearchType
        SenderFilterType   = $Criteria.SenderFilterType
        SearchPeriod       = $Criteria.PeriodLabel
        SearchStartLocal   = $Criteria.StartLocal.ToString('yyyy-MM-dd HH:mm:ss zzz')
        SearchEndLocal     = $Criteria.EndLocal.ToString('yyyy-MM-dd HH:mm:ss zzz')
        ExportedAtLocal    = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
        ExportedAtUtc      = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
    }
}
function Export-MessageTraceSummary {
    param(
        [Parameter(Mandatory = $true)][object[]]$Results,
        [Parameter(Mandatory = $true)]$Criteria,
        [Parameter(Mandatory = $true)][bool]$SearchComplete
    )

    $path = Get-UniqueMessageTraceExportPath -BaseName 'MessageTrace-Summary'
    $auditTarget = New-MessageTraceAuditTarget -Criteria $Criteria
    try {
        $rows = @($Results | ForEach-Object {
            ConvertTo-MessageTraceSummaryExportRow -Trace $_ -Criteria $Criteria -SearchComplete $SearchComplete
        })
        $rows | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        Write-AuditRecord -Action 'ExportMessageTraceSummary' -Target $auditTarget -Result 'Failed' -Verified $false -Details $path -ErrorMessage $message
        throw
    }

    Write-AuditRecord -Action 'ExportMessageTraceSummary' -Target $auditTarget -Result 'Success' -Verified $true -Details ("Path={0}; RowCount={1}; SearchComplete={2}" -f $path, $Results.Count, $SearchComplete)
    Write-Host ("Summary export created: {0}" -f $path) -ForegroundColor Green
    return $path
}
function Export-MessageTraceDetails {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Results,
        [Parameter(Mandatory = $true)]$Criteria,
        [Parameter(Mandatory = $true)]$SearchResult,
        [Parameter(Mandatory = $true)][hashtable]$DetailCache,
        [string]$BaseName = 'MessageTrace-Details'
    )

    $rows = New-Object System.Collections.ArrayList
    $coverage = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    foreach ($trace in @($Results | Where-Object { $null -ne $_ })) {
        $key = Get-MessageTraceDetailKey $trace $SearchResult
        if ($seen.ContainsKey($key)) { continue }
        $seen[$key] = $true
        $entry = $DetailCache[$key]
        $events = if ($entry) { $entry.Events }
        $events = @($events | Where-Object { $null -ne $_ })
        $window = $SearchResult.WindowsByResult[(Get-MessageTraceResultKey $trace)]

        $messageTraceId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'MessageTraceId')
        $messageId = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'MessageId')
        $sender = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'SenderAddress')
        $recipient = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'RecipientAddress')
        $subject = ConvertTo-PlainString (Get-SafeProperty -InputObject $Trace -Name 'Subject')
        $lastEvent = if ($events.Count) { $events[-1] }
        $lastUtc = if ($lastEvent) { Get-MessageTraceDetailUtc $lastEvent } else { [datetime]::MinValue }
        $coverage.Add([pscustomobject]@{
            MessageTraceId = $messageTraceId; MessageId = $messageId; RecipientAddress = $recipient
            WindowStartUtc = $(if ($window) { $window.StartUtc.ToString('o') })
            WindowEndUtc = $(if ($window) { $window.EndUtc.ToString('o') })
            SearchComplete = $SearchResult.Complete
            DetailStatus = if ($entry) { $entry.Status } else { 'NotRequested' }
            EventCount = $events.Count; LastEvent = Get-SafeProperty $lastEvent 'Event'
            LastEventUtc = $(if ($lastUtc -ne [datetime]::MinValue) { $lastUtc.ToString('o') })
            Error = $(if ($entry) { $entry.Error })
            SearchIncompleteReason = $SearchResult.IncompleteReason
        })
        foreach ($detail in $events) {
            $eventUtc = Get-MessageTraceDetailUtc -Detail $detail
            $eventLocal = if ($eventUtc -eq [DateTime]::MinValue) { $null } else { ConvertFrom-MessageTraceUtc -UtcDateTime $eventUtc }
            [void]$rows.Add([pscustomobject][ordered]@{
                EventTimeLocal  = if ($eventLocal) { $eventLocal.ToString('yyyy-MM-dd HH:mm:ss zzz') } else { '' }
                EventTimeUtc    = if ($eventUtc -ne [DateTime]::MinValue) { $eventUtc.ToString('yyyy-MM-dd HH:mm:ssZ') } else { '' }
                LocalTimeZone   = $Criteria.LocalTimeZone
                Event           = ConvertTo-PlainString (Get-SafeProperty -InputObject $detail -Name 'Event')
                Action          = ConvertTo-PlainString (Get-SafeProperty -InputObject $detail -Name 'Action')
                Detail          = ConvertTo-PlainString (Get-SafeProperty -InputObject $detail -Name 'Detail')
                Data            = ConvertTo-PlainString (Get-SafeProperty -InputObject $detail -Name 'Data')
                SenderAddress   = $sender
                SenderFilterType = $Criteria.SenderFilterType
                RecipientAddress = $recipient
                Subject         = $subject
                MessageId       = $messageId
                MessageTraceId  = $messageTraceId
                ExportedAtLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
                ExportedAtUtc   = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
            })
        }
    }

    $path = Get-UniqueMessageTraceExportPath -BaseName $BaseName
    $coveragePath = [IO.Path]::ChangeExtension($path, 'coverage.csv')
    $complete = $SearchResult.Complete -and @($coverage | Where-Object { $_.DetailStatus -in @('Failed', 'NotRequested') }).Count -eq 0
    $auditTarget = New-MessageTraceAuditTarget -Criteria $Criteria
    try {
        Export-ToolkitEvidenceCsv -LiteralPath $path -Rows $rows.ToArray() -Columns @(
            'EventTimeLocal','EventTimeUtc','LocalTimeZone','Event','Action','Detail','Data','SenderAddress','SenderFilterType',
            'RecipientAddress','Subject','MessageId','MessageTraceId','ExportedAtLocal','ExportedAtUtc')
        Export-ToolkitEvidenceCsv -LiteralPath $coveragePath -Rows $coverage.ToArray() -Columns @(
            'MessageTraceId','MessageId','RecipientAddress','WindowStartUtc','WindowEndUtc','SearchComplete','DetailStatus',
            'EventCount','LastEvent','LastEventUtc','Error','SearchIncompleteReason')
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        Write-AuditRecord -Action 'ExportMessageTraceDetails' -Target $auditTarget -Result 'Failed' -Verified $false -Details $path -ErrorMessage $message
        throw
    }

    Write-AuditRecord -Action 'ExportMessageTraceDetails' -Target $auditTarget -Result $(if ($complete) { 'Success' } else { 'Partial' }) -Verified $complete -Details ("Scope={0}; EventRowCount={1}; SearchComplete={2}" -f $coverage.Count, $rows.Count, $SearchResult.Complete)
    Write-Host ("Detail events: {0}; coverage: {1}" -f $path, $coveragePath)
    if (-not $complete) { Write-Warning 'Partial collection. Review both search completeness and per-recipient detail status.' }
    return $path
}
function Invoke-MessageTraceBulkDetailRetrieval {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Results,
        [Parameter(Mandatory = $true)]$Criteria,
        [Parameter(Mandatory = $true)]$SearchResult,
        [Parameter(Mandatory = $true)][hashtable]$DetailCache
    )

    if ($Results.Count -gt $script:MessageTraceBulkDetailLimit) {
        Write-Warning ("Bulk detail retrieval is limited to {0} trace results. Narrow the search or retrieve individual message details." -f $script:MessageTraceBulkDetailLimit)
        return $false
    }
    if (-not (Confirm-Action -Prompt ("Retrieve or retry details for {0} scoped trace result(s)? Transient errors may require additional requests" -f $Results.Count) -Default No)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return $false
    }

    $failedCount = 0
    for ($index = 0; $index -lt $Results.Count; $index++) {
        $trace = $Results[$index]
        if ($null -eq $trace) { continue }
        Write-Progress -Activity 'Retrieving message trace details' -Status ("Message {0} of {1}" -f ($index + 1), $Results.Count) -PercentComplete ((($index + 1) / $Results.Count) * 100)
        $entry = Get-CachedMessageTraceDetail $trace $SearchResult $DetailCache -RetryFailed
        if ($entry.Status -eq 'Failed') {
            $failedCount++
            Write-Warning $entry.Error
        }
    }
    Write-Progress -Activity 'Retrieving message trace details' -Completed

    $auditTarget = New-MessageTraceAuditTarget -Criteria $Criteria
    $complete = $failedCount -eq 0 -and $SearchResult.Complete
    $result = if ($complete) { 'Success' } else { 'Partial' }
    Write-AuditRecord -Action 'RetrieveBulkMessageTraceDetails' -Target $auditTarget -Result $result -Verified $complete -Details ("Requested={0}; Failed={1}; SearchComplete={2}" -f $Results.Count, $failedCount, $SearchResult.Complete)
    return $true
}
function Invoke-MessageTraceExportMenu {
    param(
        [Parameter(Mandatory = $true)][object[]]$Results,
        [Parameter(Mandatory = $true)]$Criteria,
        [Parameter(Mandatory = $true)]$SearchResult,
        [Parameter(Mandatory = $true)][hashtable]$DetailCache,
        $LastSelectedTrace
    )

    while ($true) {
        Write-Host ''
        Write-Host 'Message trace exports' -ForegroundColor Cyan
        Write-Host '[1] Export trace summary'
        Write-Host '[2] Export selected message details'
        Write-Host '[3] Export summary and all details already retrieved'
        Write-Host '[4] Retrieve or retry details for the current result scope, then export coverage and events'
        Show-ToolkitNavigationOptions -Service Exchange

        switch ((Read-Host 'Selection').Trim()) {
            '1' {
                Export-MessageTraceSummary -Results $Results -Criteria $Criteria -SearchComplete $SearchResult.Complete | Out-Null
                return
            }
            '2' {
                if (-not $LastSelectedTrace) {
                    Write-Warning 'Select and view a trace result before exporting its detailed events.'
                    continue
                }
                Export-MessageTraceDetails -Results @($LastSelectedTrace) -Criteria $Criteria -SearchResult $SearchResult -DetailCache $DetailCache -BaseName 'MessageTrace-Selected-Details' | Out-Null
                return
            }
            '3' {
                Export-MessageTraceSummary -Results $Results -Criteria $Criteria -SearchComplete $SearchResult.Complete | Out-Null
                Export-MessageTraceDetails -Results $Results -Criteria $Criteria -SearchResult $SearchResult -DetailCache $DetailCache | Out-Null
                return
            }
            '4' {
                if (Invoke-MessageTraceBulkDetailRetrieval -Results $Results -Criteria $Criteria -SearchResult $SearchResult -DetailCache $DetailCache) {
                    Export-MessageTraceDetails -Results $Results -Criteria $Criteria -SearchResult $SearchResult -DetailCache $DetailCache -BaseName 'MessageTrace-Scoped-Details' | Out-Null
                    return
                }
            }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            default { Write-Warning 'Enter a number from 0 through 4.' }
        }
    }
}
function Invoke-MessageTraceResultsMenu {
    param(
        [Parameter(Mandatory = $true)]$SearchResult,
        [Parameter(Mandatory = $true)]$Criteria
    )

    $results = @($SearchResult.Results)
    if ($results.Count -eq 0) {
        return 'NoResults'
    }

    $detailCache = @{}
    $lastSelectedTrace = $null
    $pageSize = $script:MessageTracePageSize
    $pageCount = [int][Math]::Ceiling($results.Count / [double]$pageSize)
    $pageIndex = $pageCount - 1

    while ($true) {
        $startIndex = $pageIndex * $pageSize
        $endIndex = [Math]::Min($results.Count - 1, $startIndex + $pageSize - 1)
        Write-Host ''
        Write-Host 'Message trace results' -ForegroundColor Cyan
        Write-Host ("Local time zone: {0}" -f $Criteria.LocalTimeZone) -ForegroundColor Gray
        if (-not $SearchResult.Complete) {
            Write-Host ("INCOMPLETE RESULT SET: {0}" -f $SearchResult.IncompleteReason) -ForegroundColor Red
        }
        Write-Host ''

        for ($index = $startIndex; $index -le $endIndex; $index++) {
            $trace = $results[$index]
            $receivedUtc = Get-MessageTraceReceivedUtc -Trace $trace
            $status = ConvertTo-PlainString (Get-SafeProperty -InputObject $trace -Name 'Status')
            Write-Host ("[{0}] {1}  {2}" -f ($index + 1), (Format-MessageTraceLocalTime -UtcDateTime $receivedUtc), $status) -ForegroundColor (Get-MessageTraceStatusColor -Status $status)
            Write-Host ("    From    : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $trace -Name 'SenderAddress')))
            Write-Host ("    To      : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $trace -Name 'RecipientAddress')))
            Write-Host ("    Subject : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $trace -Name 'Subject')))
            Write-Host ''
        }

        if ($results.Count) {
            Write-Host ("Showing {0}-{1} of {2} scoped results. The newest result is at the bottom of the final page." -f ($startIndex + 1), ($endIndex + 1), $results.Count) -ForegroundColor Yellow
        }
        else { Write-Host 'No rows match this filter; clear it to return to the original search.' }
        if ($lastSelectedTrace) { Write-Host ("Selected recipient: {0}; trace {1}" -f $lastSelectedTrace.RecipientAddress, $lastSelectedTrace.MessageTraceId) }
        Write-Host 'Enter a result number to view delivery details.'
        if ($pageIndex -lt ($pageCount - 1)) { Write-Host '[N] Next/newer page' }
        if ($pageIndex -gt 0) { Write-Host '[P] Previous/older page' }
        Write-Host '[F] Filter existing results by recipient and/or status'
        Write-Host '[U] Clear results filter'
        Write-Host '[I] Investigate the selected recipient (mailbox forwarding and optional rules)'
        Write-Host '[C] Export the selected trace case summary (no additional live reads)'
        Write-Host '[E] Export results in the current scope'
        Write-Host '[R] New search'
        Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Message trace menu'

        $selection = (Read-Host 'Selection').Trim()
        if ($selection -ieq 'N') {
            if ($pageIndex -lt ($pageCount - 1)) { $pageIndex++ } else { Write-Warning 'This is already the newest page.' }
            continue
        }
        if ($selection -ieq 'P') {
            if ($pageIndex -gt 0) { $pageIndex-- } else { Write-Warning 'This is already the oldest page.' }
            continue
        }
        if ($selection -ieq 'E') {
            if (-not $results.Count) { continue }
            Invoke-MessageTraceExportMenu -Results $results -Criteria $Criteria -SearchResult $SearchResult -DetailCache $detailCache -LastSelectedTrace $lastSelectedTrace
            continue
        }
        if ($selection -in @('F','U')) {
            if ($selection -ieq 'F') {
                $recipientFilter = (Read-Host 'Exact recipient address (Enter for any, 0 to cancel)').Trim()
                if ($recipientFilter -eq '0') { continue }
                if ($recipientFilter -eq '00') { Invoke-CurrentServiceHome }
                $statusFilter = (Read-Host 'Exact trace status (Enter for any, 0 to cancel)').Trim()
                if ($statusFilter -eq '0') { continue }
                if ($statusFilter -eq '00') { Invoke-CurrentServiceHome }
                $results = @(Select-MessageTraceScope $SearchResult.Results $recipientFilter $statusFilter)
            }
            else { $results = @($SearchResult.Results) }
            $pageCount = [Math]::Max(1, [int][Math]::Ceiling($results.Count / [double]$pageSize))
            $pageIndex = $pageCount - 1
            $lastSelectedTrace = $null
            continue
        }
        if ($selection -in @('I','C')) {
            if (-not $lastSelectedTrace) { Write-Warning 'Select a displayed row first.'; continue }
            $sections = @(Get-ExchangeSelectedTraceSections -SearchResult $SearchResult -Selection @($lastSelectedTrace) `
                -Recipient $lastSelectedTrace.RecipientAddress -DetailCache $detailCache)
            if ($selection -ieq 'I') {
                Invoke-ExchangeMailboxInvestigation -Recipient $lastSelectedTrace.RecipientAddress -TraceSections $sections
            }
            else { Export-ExchangeInvestigation -Kind 'DeliveryCase' -Recipient $lastSelectedTrace.RecipientAddress -Sections $sections | Out-Null }
            continue
        }
        if ($selection -ieq 'R') {
            return 'NewSearch'
        }
        if ($selection -eq '0') {
            return 'Back'
        }
        if ($selection -eq '00') {
            Invoke-ToolkitNavigation -Destination ExchangeHome
        }
        $selectionNumber = 0
        if ([int]::TryParse($selection, [ref]$selectionNumber) -and $selectionNumber -ge ($startIndex + 1) -and $selectionNumber -le ($endIndex + 1)) {
            $lastSelectedTrace = $results[$selectionNumber - 1]
            try {
                Show-MessageTraceDetail -Trace $lastSelectedTrace -Criteria $Criteria -SearchResult $SearchResult -DetailCache $detailCache
            }
            catch {
                Write-Host ("Detail lookup failed: {0}" -f (Get-MessageTraceFriendlyError -ErrorRecord $_)) -ForegroundColor Red
            }
            continue
        }
        Write-Warning 'Enter a displayed row number or one of the displayed actions.'
    }
}
function Invoke-MessageTraceMenu {
    Assert-MessageTraceCommands

    while ($true) {
        Write-Host ''
        Write-Host 'Exchange message trace' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Common searches'
        Write-Host '[1] Messages sent by an address'
        Write-Host '[2] Messages received by an address'
        Write-Host '[3] Messages between a sender and recipient'
        Write-Host ''
        Write-Host 'Targeted searches'
        Write-Host '[4] Search by Internet Message-ID'
        Write-Host '[5] Advanced search'
        Write-Host '[6] Search by Exchange trace ID'
        Write-Host ''
        Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Exchange Online administration'

        $searchType = switch ((Read-Host 'Selection').Trim()) {
            '1' { 'Sender' }
            '2' { 'Recipient' }
            '3' { 'Between' }
            '4' { 'MessageId' }
            '5' { 'Advanced' }
            '6' { 'TraceId' }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            default {
                Write-Warning 'Enter a number from 0 through 6.'
                ''
            }
        }
        if (-not $searchType) {
            continue
        }

        $criteria = Read-MessageTraceCriteria -SearchType $searchType
        if (-not $criteria) {
            if (-not $script:MessageTraceWizardCancelled) {
                Write-Host 'Message trace search was not started.' -ForegroundColor Yellow
            }
            continue
        }

        Show-MessageTraceCriteria -Criteria $criteria
        if (-not (Confirm-Action -Prompt 'Run this message trace?' -Default Yes)) {
            Write-Host 'Cancelled.' -ForegroundColor Yellow
            continue
        }

        $auditTarget = New-MessageTraceAuditTarget -Criteria $criteria
        try {
            $searchResult = Invoke-MessageTraceSearch -Criteria $criteria
            $resultCount = @($searchResult.Results).Count
            $auditResult = if ($searchResult.Complete) { 'Success' } else { 'Partial' }
            $auditDetails = Get-MessageTraceCriteriaDetails -Criteria $criteria -ResultCount $resultCount -QueryCount $searchResult.QueryCount -Complete $searchResult.Complete
            if (-not $searchResult.Complete) {
                $auditDetails = '{0}; IncompleteReason={1}' -f $auditDetails, $searchResult.IncompleteReason
            }
            Write-AuditRecord -Action 'SearchMessageTrace' -Target $auditTarget -Result $auditResult -Verified $searchResult.Complete -Details $auditDetails
        }
        catch {
            $message = Get-ExceptionText -ErrorRecord $_
            Write-AuditRecord -Action 'SearchMessageTrace' -Target $auditTarget -Result 'Failed' -Verified $false -Details (Get-MessageTraceCriteriaDetails -Criteria $criteria) -ErrorMessage $message
            Write-Host ("Message trace failed: {0}" -f (Get-MessageTraceFriendlyError -ErrorRecord $_)) -ForegroundColor Red
            continue
        }

        $resultCount = @($searchResult.Results).Count
        if ($resultCount -eq 0) {
            Write-Host 'No matching messages were found for the selected filters and time range.' -ForegroundColor Yellow
            continue
        }

        Write-Host ("Found {0:N0} message trace result(s) using {1} Exchange request(s)." -f $resultCount, $searchResult.QueryCount) -ForegroundColor Green
        if (-not $searchResult.Complete) {
            Write-Host $searchResult.IncompleteReason -ForegroundColor Red
        }

        $resultAction = Invoke-MessageTraceResultsMenu -SearchResult $searchResult -Criteria $criteria
        if ($resultAction -eq 'NewSearch') {
            continue
        }
    }
}
function Get-AcceptedSmtpDomains {
    $acceptedDomains = Invoke-ReadWithRetry -Operation 'Read accepted email domains' -ScriptBlock {
        @(Get-AcceptedDomain -ErrorAction Stop)
    }

    return @($acceptedDomains | ForEach-Object {
        $domainName = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'DomainName')
        if ($domainName -and $domainName -notmatch '^\*\.') {
            [pscustomobject]@{
                DomainName = $domainName
                DomainType = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'DomainType')
                IsDefault  = Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'Default' -DefaultValue $false)
            }
        }
    } | Sort-Object @{ Expression = { if ($_.IsDefault) { 0 } else { 1 } } }, DomainName)
}
function Read-NewPrimarySmtpAddress {
    $acceptedDomains = @(Get-AcceptedSmtpDomains)
    if ($acceptedDomains.Count -eq 0) {
        throw 'Exchange Online returned no usable accepted email domains.'
    }

    $defaultDomainIndex = -1
    for ($index = 0; $index -lt $acceptedDomains.Count; $index++) {
        if ($acceptedDomains[$index].DomainName -ieq $script:PreferredCreationDomain) {
            $defaultDomainIndex = $index
            break
        }
    }
    if ($script:PreferredCreationDomain -and $defaultDomainIndex -lt 0) {
        Write-Warning 'The configured preferred creation domain is not an accepted domain. Select an address explicitly.'
    }

    while ($true) {
        $localPart = Read-RequiredText -Prompt 'Email address: enter only the part before @ (example: project-mailbox)' -MaximumLength 64
        if ($localPart -match '[@\s]') {
            Write-Warning "Enter only the part before @. Do not include @, a domain, or spaces."
            continue
        }

        $validationAddress = $localPart + '@' + $acceptedDomains[0].DomainName
        try {
            $parsedValidationAddress = [System.Net.Mail.MailAddress]$validationAddress
        }
        catch {
            Write-Warning ("'{0}' cannot be used as an email address name. Check the characters and try again." -f $localPart)
            continue
        }
        if ($parsedValidationAddress.Address -ine $validationAddress) {
            Write-Warning ("'{0}' cannot be used as an email address name. Check the characters and try again." -f $localPart)
            continue
        }
        break
    }

    Write-Host ''
    Write-Host 'Choose the complete email address' -ForegroundColor Cyan
    for ($index = 0; $index -lt $acceptedDomains.Count; $index++) {
        $defaultMarker = if ($index -eq $defaultDomainIndex) { ' [default]' } else { '' }
        $candidateAddress = $localPart + '@' + $acceptedDomains[$index].DomainName
        Write-Host ("[{0}] {1} ({2}){3}" -f ($index + 1), $candidateAddress, $acceptedDomains[$index].DomainType, $defaultMarker)
    }
    Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Cancel'

    while ($true) {
        $prompt = if ($defaultDomainIndex -ge 0) { "Email address selection [$($defaultDomainIndex + 1)]" } else { 'Email address selection (0 to cancel)' }
        $selectionText = Read-Host $prompt
        if ($defaultDomainIndex -ge 0 -and [string]::IsNullOrWhiteSpace($selectionText)) {
            $selectionText = [string]($defaultDomainIndex + 1)
        }
        if ($selectionText -eq '0') {
            return ''
        }
        if ($selectionText -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        $selection = 0
        if (-not [int]::TryParse($selectionText, [ref]$selection) -or $selection -lt 1 -or $selection -gt $acceptedDomains.Count) {
            Write-Warning ("Enter a number from 0 through {0}." -f $acceptedDomains.Count)
            continue
        }

        $smtpAddress = $localPart + '@' + $acceptedDomains[$selection - 1].DomainName
        try {
            $parsedAddress = [System.Net.Mail.MailAddress]$smtpAddress
        }
        catch {
            throw "'$smtpAddress' is not a valid SMTP address."
        }

        if ($parsedAddress.Address -ine $smtpAddress) {
            throw "'$smtpAddress' is not a valid SMTP address."
        }
        Write-Host ("Selected email address: {0}" -f $smtpAddress) -ForegroundColor Cyan
        return $smtpAddress
    }
}
function ConvertTo-SuggestedAlias {
    param([Parameter(Mandatory = $true)][string]$PrimarySmtpAddress)

    $localPart = ($PrimarySmtpAddress -split '@', 2)[0]
    $alias = $localPart -replace '[^A-Za-z0-9._-]', '-'
    $alias = $alias -replace '\.{2,}', '.'
    $alias = $alias.Trim([char[]]'.')
    if ($alias.Length -gt 64) {
        $alias = $alias.Substring(0, 64).TrimEnd([char[]]'.')
    }
    if (-not $alias) {
        $alias = 'recipient'
    }
    return $alias
}
function Test-NewRecipientAlias {
    param([Parameter(Mandatory = $true)][string]$Alias)

    if ($Alias.Length -lt 1 -or $Alias.Length -gt 64) {
        return $false
    }
    if ($Alias -notmatch '^[A-Za-z0-9_-](?:[A-Za-z0-9._-]*[A-Za-z0-9_-])?$') {
        return $false
    }
    if ($Alias -match '\.\.') {
        return $false
    }
    return $true
}
function Read-NewRecipientAlias {
    param([Parameter(Mandatory = $true)][string]$PrimarySmtpAddress)

    $suggestedAlias = ConvertTo-SuggestedAlias -PrimarySmtpAddress $PrimarySmtpAddress
    while ($true) {
        $alias = Read-Host ("Alias [{0}]" -f $suggestedAlias)
        if ([string]::IsNullOrWhiteSpace($alias)) {
            $alias = $suggestedAlias
        }
        else {
            $alias = $alias.Trim()
        }

        if (Test-NewRecipientAlias -Alias $alias) {
            return $alias
        }

        Write-Warning 'Use 1-64 letters, numbers, periods, hyphens, or underscores. A period cannot be first, last, or repeated.'
    }
}
function Escape-ExchangeFilterLiteral {
    param([Parameter(Mandatory = $true)][string]$Value)

    return $Value.Replace("'", "''")
}
function Find-NewRecipientCollisions {
    param(
        [Parameter(Mandatory = $true)][string]$PrimarySmtpAddress,
        [Parameter(Mandatory = $true)][string]$Alias,
        [Parameter(Mandatory = $true)][string]$Name
    )

    $collisions = @{}
    $identityMatch = Resolve-ExchangeTargetObject -Identity $PrimarySmtpAddress -ExactOnly
    if ($identityMatch) {
        $key = if ($identityMatch.ObjectId) { $identityMatch.ObjectId } else { $identityMatch.Identity }
        $collisions[$key] = $identityMatch
    }

    $aliasLiteral = Escape-ExchangeFilterLiteral -Value $Alias
    $nameLiteral = Escape-ExchangeFilterLiteral -Value $Name
    $filterMatches = Invoke-ReadWithRetry -Operation 'Check recipient name and alias uniqueness' -ScriptBlock {
        @(Get-EXORecipient -Filter "Alias -eq '$aliasLiteral' -or Name -eq '$nameLiteral'" -ResultSize Unlimited -Properties DisplayName, Alias, PrimarySmtpAddress, RecipientTypeDetails, ExternalDirectoryObjectId -ErrorAction Stop)
    }

    foreach ($recipient in $filterMatches) {
        $target = ConvertTo-TargetFromExchangeRecipient -Recipient $recipient
        $key = if ($target.ObjectId) { $target.ObjectId } else { $target.Identity }
        $collisions[$key] = $target
    }

    return @($collisions.Values)
}
function Assert-NewRecipientIdentityAvailable {
    param(
        [Parameter(Mandatory = $true)][string]$PrimarySmtpAddress,
        [Parameter(Mandatory = $true)][string]$Alias,
        [Parameter(Mandatory = $true)][string]$Name
    )

    $collisions = @(Find-NewRecipientCollisions -PrimarySmtpAddress $PrimarySmtpAddress -Alias $Alias -Name $Name)
    if ($collisions.Count -eq 0) {
        return
    }

    Write-Host ''
    Write-Host 'Creation blocked because an existing recipient conflicts with the requested identity:' -ForegroundColor Red
    $collisions | Select-Object DisplayName, Type, PrimarySmtpAddress, Alias, ObjectId | Format-Table -AutoSize | Out-Host
    throw 'The requested SMTP address, alias, or Exchange object name is already in use.'
}
function New-ProvisionalCreationTarget {
    param(
        [Parameter(Mandatory = $true)][string]$Type,
        [Parameter(Mandatory = $true)][string]$DisplayName,
        [Parameter(Mandatory = $true)][string]$PrimarySmtpAddress,
        [Parameter(Mandatory = $true)][string]$Alias
    )

    return [pscustomobject]@{
        Type               = $Type
        Backend            = 'Exchange'
        DisplayName        = $DisplayName
        Identity           = $PrimarySmtpAddress
        PrimarySmtpAddress = $PrimarySmtpAddress
        Alias              = $Alias
        ObjectId           = ''
        Supported          = $true
        ReadOnlyReason     = ''
        Raw                = $null
    }
}
function Wait-NewExchangeTarget {
    param(
        [Parameter(Mandatory = $true)][string]$PrimarySmtpAddress,
        [Parameter(Mandatory = $true)][string]$Alias,
        [Parameter(Mandatory = $true)][string]$ExpectedType
    )

    foreach ($delay in @(0, 2, 4, 8, 12, 20)) {
        if ($delay -gt 0) {
            Start-Sleep -Seconds $delay
        }

        try {
            $target = Resolve-ExchangeTargetObject -Identity $PrimarySmtpAddress -ExactOnly
        }
        catch {
            if ((Test-TransientError -ErrorRecord $_) -or (Test-NotFoundError -ErrorRecord $_)) {
                continue
            }
            throw
        }

        if (-not $target) {
            continue
        }
        if ($target.Type -ne $ExpectedType) {
            throw ("The new address resolved as '{0}' instead of '{1}'." -f $target.Type, $ExpectedType)
        }
        if ($target.Alias -ine $Alias) {
            throw ("The new recipient alias resolved as '{0}' instead of '{1}'." -f $target.Alias, $Alias)
        }

        return $target
    }

    return $null
}
function Invoke-ExchangeRecipientCreationSafe {
    param(
        [Parameter(Mandatory = $true)]$ProvisionalTarget,
        [Parameter(Mandatory = $true)][string]$Action,
        [Parameter(Mandatory = $true)][scriptblock]$CreateScript,
        [Parameter(Mandatory = $true)][string]$Details
    )

    $correlationId = [guid]::NewGuid().ToString()
    $lastError = $null

    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        $existingTarget = $null
        try {
            $existingTarget = Resolve-ExchangeTargetObject -Identity $ProvisionalTarget.PrimarySmtpAddress -ExactOnly
        }
        catch {
            if (-not (Test-NotFoundError -ErrorRecord $_)) {
                $message = Get-ExceptionText -ErrorRecord $_
                Write-AuditRecord -Action $Action -Target $ProvisionalTarget -PreviousState 'Unknown' -RequestedState 'Present' -Result 'PreCheckFailed' -Verified $false -CorrelationId $correlationId -Details $Details -ErrorMessage $message
                throw
            }
        }
        if ($existingTarget) {
            if ($existingTarget.Type -eq $ProvisionalTarget.Type -and $existingTarget.Alias -ieq $ProvisionalTarget.Alias -and $attempt -gt 1) {
                Write-Host 'The created object was confirmed before retrying; no duplicate creation request was sent.' -ForegroundColor Green
                Write-AuditRecord -Action $Action -Target $existingTarget -PreviousState 'Absent' -RequestedState 'Present' -Result 'SuccessAfterVerification' -Verified $true -CorrelationId $correlationId -Details $Details
                return $existingTarget
            }
            $message = "A recipient now exists at '$($ProvisionalTarget.PrimarySmtpAddress)'. Creation was stopped to prevent a duplicate."
            Write-AuditRecord -Action $Action -Target $existingTarget -PreviousState 'Present' -RequestedState 'Present' -Result 'Collision' -Verified $false -CorrelationId $correlationId -Details $Details -ErrorMessage $message
            throw $message
        }

        $writeHadTransientError = $false
        try {
            & $CreateScript
            $lastError = $null
        }
        catch {
            $lastError = $_
            $writeHadTransientError = Test-TransientError -ErrorRecord $_
        }

        try {
            $createdTarget = Wait-NewExchangeTarget -PrimarySmtpAddress $ProvisionalTarget.PrimarySmtpAddress -Alias $ProvisionalTarget.Alias -ExpectedType $ProvisionalTarget.Type
        }
        catch {
            $verificationMessage = Get-ExceptionText -ErrorRecord $_
            Write-AuditRecord -Action $Action -Target $ProvisionalTarget -PreviousState 'Absent' -RequestedState 'Present' -Result 'FailedVerification' -Verified $false -CorrelationId $correlationId -Details $Details -ErrorMessage $verificationMessage
            throw
        }
        if ($createdTarget) {
            $result = if ($lastError) { 'SuccessAfterVerification' } else { 'Success' }
            if ($createdTarget.Raw) {
                Update-ExchangeRecipientDirectoryCache -Recipient $createdTarget.Raw
            }
            else {
                Clear-ExchangeRecipientDirectoryCache
            }
            Write-Host ("Creation completed and verified: {0} <{1}>." -f $createdTarget.DisplayName, $createdTarget.PrimarySmtpAddress) -ForegroundColor Green
            Write-AuditRecord -Action $Action -Target $createdTarget -PreviousState 'Absent' -RequestedState 'Present' -Result $result -Verified $true -CorrelationId $correlationId -Details $Details
            return $createdTarget
        }

        if ($lastError -and -not $writeHadTransientError) {
            $message = Get-ExceptionText -ErrorRecord $lastError
            Write-AuditRecord -Action $Action -Target $ProvisionalTarget -PreviousState 'Absent' -RequestedState 'Present' -Result 'Failed' -Verified $false -CorrelationId $correlationId -Details $Details -ErrorMessage $message
            throw $lastError
        }

        if (-not $lastError) {
            break
        }

        if ($attempt -lt $script:WriteAttemptCount) {
            Write-Warning 'The creation request returned a transient error and the object is still absent. Retrying once after verification.'
        }
    }

    $errorText = 'The creation request completed, but the new Exchange recipient could not be verified.'
    if ($lastError) {
        $errorText = Get-ExceptionText -ErrorRecord $lastError
    }
    Write-AuditRecord -Action $Action -Target $ProvisionalTarget -PreviousState 'Absent' -RequestedState 'Present' -Result 'FailedVerification' -Verified $false -CorrelationId $correlationId -Details $Details -ErrorMessage $errorText
    throw $errorText
}
function Get-SharedMailboxSentItemCopyState {
    param([Parameter(Mandatory = $true)]$Target)

    if ($Target.Type -ne 'SharedMailbox') {
        throw 'Sent-item copy controls are available only for shared mailboxes.'
    }

    $mailbox = Invoke-ReadWithRetry -Operation 'Read shared-mailbox sent-item settings' -ScriptBlock {
        Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
    }

    return [pscustomobject]@{
        SendAsEnabled       = Test-BooleanTrue (Get-SafeProperty -InputObject $mailbox -Name 'MessageCopyForSentAsEnabled' -DefaultValue $false)
        SendOnBehalfEnabled = Test-BooleanTrue (Get-SafeProperty -InputObject $mailbox -Name 'MessageCopyForSendOnBehalfEnabled' -DefaultValue $false)
    }
}
function Test-SharedMailboxSentItemCopyState {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$SendAsEnabled,
        [Parameter(Mandatory = $true)][bool]$SendOnBehalfEnabled
    )

    $state = Get-SharedMailboxSentItemCopyState -Target $Target
    return ($state.SendAsEnabled -eq $SendAsEnabled -and $state.SendOnBehalfEnabled -eq $SendOnBehalfEnabled)
}
function ConvertTo-SharedMailboxSentItemCopyStateText {
    param(
        [Parameter(Mandatory = $true)][bool]$SendAsEnabled,
        [Parameter(Mandatory = $true)][bool]$SendOnBehalfEnabled
    )

    return ('SendAs={0}; SendOnBehalf={1}' -f $SendAsEnabled, $SendOnBehalfEnabled)
}
function Show-SharedMailboxSentItemCopyState {
    param([Parameter(Mandatory = $true)]$Target)

    $state = Get-SharedMailboxSentItemCopyState -Target $Target
    Write-Host ''
    Write-Host 'Shared-mailbox sent-item copies' -ForegroundColor Cyan
    [pscustomobject]@{
        'Send As messages'        = if ($state.SendAsEnabled) { 'Enabled' } else { 'Disabled' }
        'Send on Behalf messages' = if ($state.SendOnBehalfEnabled) { 'Enabled' } else { 'Disabled' }
    } | Format-List | Out-Host
    return $state
}
function Set-SharedMailboxSentItemCopiesSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$SendAsEnabled,
        [Parameter(Mandatory = $true)][bool]$SendOnBehalfEnabled
    )

    $correlationId = [guid]::NewGuid().ToString()
    $previous = Get-SharedMailboxSentItemCopyState -Target $Target
    $previousState = ConvertTo-SharedMailboxSentItemCopyStateText -SendAsEnabled $previous.SendAsEnabled -SendOnBehalfEnabled $previous.SendOnBehalfEnabled
    $requestedState = ConvertTo-SharedMailboxSentItemCopyStateText -SendAsEnabled $SendAsEnabled -SendOnBehalfEnabled $SendOnBehalfEnabled

    if ($previous.SendAsEnabled -eq $SendAsEnabled -and $previous.SendOnBehalfEnabled -eq $SendOnBehalfEnabled) {
        Write-Host 'No change required: the requested sent-item copy settings are already configured.' -ForegroundColor Yellow
        Write-AuditRecord -Action 'SetSharedMailboxSentItemCopies' -Target $Target -Permission 'SentItemCopies' -PreviousState $previousState -RequestedState $requestedState -Result 'NoChange' -Verified $true -CorrelationId $correlationId
        return
    }

    $lastError = $null
    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        if ($attempt -gt 1) {
            if (Test-SharedMailboxSentItemCopyState -Target $Target -SendAsEnabled $SendAsEnabled -SendOnBehalfEnabled $SendOnBehalfEnabled) {
                Write-Host 'The requested sent-item settings were confirmed before retrying; no duplicate write was sent.' -ForegroundColor Green
                Write-AuditRecord -Action 'SetSharedMailboxSentItemCopies' -Target $Target -Permission 'SentItemCopies' -PreviousState $previousState -RequestedState $requestedState -Result 'SuccessAfterVerification' -Verified $true -CorrelationId $correlationId
                return
            }
        }

        $writeHadTransientError = $false
        try {
            Set-Mailbox -Identity $Target.Identity `
                -MessageCopyForSentAsEnabled $SendAsEnabled `
                -MessageCopyForSendOnBehalfEnabled $SendOnBehalfEnabled `
                -ErrorAction Stop
            $lastError = $null
        }
        catch {
            $lastError = $_
            $writeHadTransientError = Test-TransientError -ErrorRecord $_
            if (-not $writeHadTransientError) {
                Start-Sleep -Seconds 2
                try {
                    if (Test-SharedMailboxSentItemCopyState -Target $Target -SendAsEnabled $SendAsEnabled -SendOnBehalfEnabled $SendOnBehalfEnabled) {
                        Write-Host 'The write returned an error, but the requested sent-item settings are present and verified.' -ForegroundColor Green
                        Write-AuditRecord -Action 'SetSharedMailboxSentItemCopies' -Target $Target -Permission 'SentItemCopies' -PreviousState $previousState -RequestedState $requestedState -Result 'SuccessAfterVerification' -Verified $true -CorrelationId $correlationId
                        return
                    }
                }
                catch {
                    # Preserve the original write error as the primary failure.
                }

                $message = Get-ExceptionText -ErrorRecord $lastError
                Write-AuditRecord -Action 'SetSharedMailboxSentItemCopies' -Target $Target -Permission 'SentItemCopies' -PreviousState $previousState -RequestedState $requestedState -Result 'Failed' -Verified $false -CorrelationId $correlationId -ErrorMessage $message
                throw $lastError
            }
        }

        foreach ($delay in @(2, 4, 8)) {
            Start-Sleep -Seconds $delay
            if (Test-SharedMailboxSentItemCopyState -Target $Target -SendAsEnabled $SendAsEnabled -SendOnBehalfEnabled $SendOnBehalfEnabled) {
                Write-Host 'Shared-mailbox sent-item copy settings were updated and verified.' -ForegroundColor Green
                Write-AuditRecord -Action 'SetSharedMailboxSentItemCopies' -Target $Target -Permission 'SentItemCopies' -PreviousState $previousState -RequestedState $requestedState -Result 'Success' -Verified $true -CorrelationId $correlationId
                return
            }
        }

        if ($attempt -lt $script:WriteAttemptCount) {
            $reason = if ($writeHadTransientError) { 'a transient service error' } else { 'the state could not yet be verified' }
            Write-Warning ("Retrying safely after {0}; current state will be checked before another write." -f $reason)
        }
    }

    $message = if ($lastError) { Get-ExceptionText -ErrorRecord $lastError } else { 'The requested sent-item copy settings could not be verified.' }
    Write-AuditRecord -Action 'SetSharedMailboxSentItemCopies' -Target $Target -Permission 'SentItemCopies' -PreviousState $previousState -RequestedState $requestedState -Result 'FailedVerification' -Verified $false -CorrelationId $correlationId -ErrorMessage $message
    throw $message
}
function Invoke-SharedMailboxSentItemCopiesMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        $state = Show-SharedMailboxSentItemCopyState -Target $Target
        Write-Host '[1] Enable both sent-item copy settings'
        Write-Host '[2] Disable both sent-item copy settings'
        Write-Host ("[3] Toggle Send As sent-item copy (currently {0})" -f $(if ($state.SendAsEnabled) { 'Enabled' } else { 'Disabled' }))
        Write-Host ("[4] Toggle Send on Behalf sent-item copy (currently {0})" -f $(if ($state.SendOnBehalfEnabled) { 'Enabled' } else { 'Disabled' }))
        Show-ToolkitNavigationOptions -Service Exchange

        $desiredSendAs = $state.SendAsEnabled
        $desiredSendOnBehalf = $state.SendOnBehalfEnabled
        $selectionIsValid = $true
        switch (Read-Host 'Selection') {
            '1' {
                $desiredSendAs = $true
                $desiredSendOnBehalf = $true
            }
            '2' {
                $desiredSendAs = $false
                $desiredSendOnBehalf = $false
            }
            '3' {
                $desiredSendAs = -not $state.SendAsEnabled
            }
            '4' {
                $desiredSendOnBehalf = -not $state.SendOnBehalfEnabled
            }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            default {
                Write-Warning 'Enter 0, 1, 2, 3, or 4.'
                $selectionIsValid = $false
            }
        }
        if (-not $selectionIsValid) { continue }

        $requestedState = ConvertTo-SharedMailboxSentItemCopyStateText -SendAsEnabled $desiredSendAs -SendOnBehalfEnabled $desiredSendOnBehalf
        if (-not (Confirm-Action -Prompt ("Apply shared-mailbox sent-item settings: {0}?" -f $requestedState) -Default Yes)) {
            Write-Host 'Cancelled.' -ForegroundColor Yellow
            continue
        }
        Set-SharedMailboxSentItemCopiesSafe -Target $Target -SendAsEnabled $desiredSendAs -SendOnBehalfEnabled $desiredSendOnBehalf
    }
}
function Set-CreatedSharedMailboxSettingsSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [string]$Notes = '',
        [bool]$HiddenFromAddressLists = $false
    )

    $correlationId = [guid]::NewGuid().ToString()
    $notesRequested = -not [string]::IsNullOrWhiteSpace($Notes)
    $details = 'HiddenFromAddressLists={0}; NotesConfigured={1}; UserPrincipalName=ExchangeManaged' -f $HiddenFromAddressLists, $notesRequested
    $lastError = $null

    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        try {
            $mailboxBefore = Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
            $hiddenBefore = Test-BooleanTrue (Get-SafeProperty -InputObject $mailboxBefore -Name 'HiddenFromAddressListsEnabled' -DefaultValue $false)
            if ($hiddenBefore -ne $HiddenFromAddressLists) {
                Set-Mailbox -Identity $Target.Identity -HiddenFromAddressListsEnabled $HiddenFromAddressLists -ErrorAction Stop
            }
            if ($notesRequested) {
                Set-User -Identity $Target.Identity -Notes $Notes -ErrorAction Stop
            }
            $lastError = $null
        }
        catch {
            $lastError = $_
            if (-not (Test-TransientError -ErrorRecord $_) -and -not (Test-NotFoundError -ErrorRecord $_)) {
                break
            }
        }

        foreach ($delay in @(2, 4, 8)) {
            Start-Sleep -Seconds $delay
            try {
                $mailbox = Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
                $hiddenMatches = (Test-BooleanTrue (Get-SafeProperty -InputObject $mailbox -Name 'HiddenFromAddressListsEnabled' -DefaultValue $false)) -eq $HiddenFromAddressLists
                $notesMatches = $true
                if ($notesRequested) {
                    $user = Get-User -Identity $Target.Identity -ErrorAction Stop
                    $notesMatches = (ConvertTo-PlainString (Get-SafeProperty -InputObject $user -Name 'Notes')) -eq $Notes
                }

                if ($hiddenMatches -and $notesMatches) {
                    Write-Host 'Shared-mailbox GAL visibility and notes were verified. The Exchange-assigned sign-in ID was not modified.' -ForegroundColor Green
                    Write-AuditRecord -Action 'ConfigureCreatedRecipient' -Target $Target -Permission 'SharedMailboxSettings' -PreviousState 'CreationDefaults' -RequestedState 'Configured' -Result 'Success' -Verified $true -CorrelationId $correlationId -Details $details
                    return $true
                }
            }
            catch {
                $lastError = $_
            }
        }
    }

    $message = if ($lastError) { Get-ExceptionText -ErrorRecord $lastError } else { 'The requested shared mailbox settings could not be verified.' }
    Write-AuditRecord -Action 'ConfigureCreatedRecipient' -Target $Target -Permission 'SharedMailboxSettings' -PreviousState 'CreationDefaults' -RequestedState 'Configured' -Result 'FailedVerification' -Verified $false -CorrelationId $correlationId -Details $details -ErrorMessage $message
    Write-Warning ("The shared mailbox was created, but an optional setting failed: {0}" -f $message)
    return $false
}
function Resolve-DistributionGroupOwners {
    $prompt = 'Owner name, alias, UPN, email, or object ID (comma-separated; 0 to cancel)'
    if ($script:DefaultDistributionGroupOwner) {
        $prompt += " [$script:DefaultDistributionGroupOwner]"
    }
    while ($true) {
        $ownerText = Read-Host $prompt
        if ([string]::IsNullOrWhiteSpace($ownerText)) {
            $ownerText = $script:DefaultDistributionGroupOwner
        }
        elseif ($ownerText.Trim() -eq '0') {
            return @()
        }

        $ownerInputs = @($ownerText -split '[,;]' | ForEach-Object { $_.Trim() } | Where-Object { $_ } | Select-Object -Unique)
        if ($ownerInputs.Count -eq 0) {
            Write-Warning 'At least one Exchange-group owner is required.'
            continue
        }

        $owners = @()
        $ownerResolutionFailed = $false
        foreach ($ownerInput in $ownerInputs) {
            try {
                $owner = Resolve-ExchangeUser -Identity $ownerInput
                if (-not $owner) {
                    if ($script:ExchangeSearchCancelled) {
                        return @()
                    }
                    $ownerResolutionFailed = $true
                    break
                }
                Write-Host ("Resolved owner: {0} <{1}>" -f $owner.DisplayName, $owner.Identity) -ForegroundColor Cyan
                $owners += $owner
            }
            catch {
                if (Test-NotFoundError -ErrorRecord $_) {
                    Write-Warning ("Owner '{0}' was not found in Exchange Online. Check the address and try again." -f $ownerInput)
                }
                else {
                    Write-Warning ("Owner '{0}' could not be resolved: {1}" -f $ownerInput, (Get-ExceptionText -ErrorRecord $_))
                }
                $ownerResolutionFailed = $true
                break
            }
        }

        if (-not $ownerResolutionFailed) {
            return $owners
        }

        Write-Host 'Please enter the complete owner list again, or enter 0 to cancel.' -ForegroundColor Yellow
    }
}
function Test-DistributionGroupOwnersMatch {
    param(
        [Parameter(Mandatory = $true)]$DistributionGroup,
        [Parameter(Mandatory = $true)]$Owners
    )

    $actualOwnerKeys = @{}
    foreach ($ownerEntry in @(Get-SafeProperty -InputObject $DistributionGroup -Name 'ManagedBy' -DefaultValue @())) {
        $principal = Resolve-PrincipalSummary -Identity $ownerEntry
        $actualOwnerKeys[$principal.Key] = $true
    }

    foreach ($owner in @($Owners)) {
        $key = if ($owner.ObjectId) { $owner.ObjectId.ToLowerInvariant() } else { $owner.Identity.ToLowerInvariant() }
        if (-not $actualOwnerKeys.ContainsKey($key)) {
            return $false
        }
    }
    return ($actualOwnerKeys.Count -eq @($Owners).Count)
}
function Set-CreatedDistributionGroupSettingsSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Owners,
        [string]$Notes = '',
        [Parameter(Mandatory = $true)][bool]$AllowExternalSenders
    )

    $correlationId = [guid]::NewGuid().ToString()
    $ownerIdentities = @($Owners | ForEach-Object { $_.Identity })
    $requireAuthentication = -not $AllowExternalSenders
    $details = 'Owners={0}; AllowExternalSenders={1}; JoinRestriction=Closed; DepartRestriction=Closed' -f ($ownerIdentities -join ','), $AllowExternalSenders
    $lastError = $null

    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        try {
            $parameters = @{
                Identity                           = $Target.Identity
                ManagedBy                          = $ownerIdentities
                MemberJoinRestriction              = 'Closed'
                MemberDepartRestriction            = 'Closed'
                RequireSenderAuthenticationEnabled = $requireAuthentication
                BypassSecurityGroupManagerCheck    = $true
                ErrorAction                        = 'Stop'
            }
            if (-not [string]::IsNullOrWhiteSpace($Notes)) {
                $parameters['Notes'] = $Notes
            }
            Set-DistributionGroup @parameters
            $lastError = $null
        }
        catch {
            $lastError = $_
            if (-not (Test-TransientError -ErrorRecord $_) -and -not (Test-NotFoundError -ErrorRecord $_)) {
                break
            }
        }

        foreach ($delay in @(2, 4, 8)) {
            Start-Sleep -Seconds $delay
            try {
                $group = Get-DistributionGroup -Identity $Target.Identity -ErrorAction Stop
                $joinMatches = (ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'MemberJoinRestriction')) -eq 'Closed'
                $departMatches = (ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'MemberDepartRestriction')) -eq 'Closed'
                $authenticationMatches = (Test-BooleanTrue (Get-SafeProperty -InputObject $group -Name 'RequireSenderAuthenticationEnabled' -DefaultValue $true)) -eq $requireAuthentication
                $ownersMatch = Test-DistributionGroupOwnersMatch -DistributionGroup $group -Owners $Owners
                $notesMatches = $true
                if (-not [string]::IsNullOrWhiteSpace($Notes)) {
                    $notesMatches = (ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'Notes')) -eq $Notes
                }

                if ($joinMatches -and $departMatches -and $authenticationMatches -and $ownersMatch -and $notesMatches) {
                    Write-AuditRecord -Action 'ConfigureCreatedRecipient' -Target $Target -Permission 'DistributionGroupSettings' -PreviousState 'CreationDefaults' -RequestedState 'Configured' -Result 'Success' -Verified $true -CorrelationId $correlationId -Details $details
                    return $true
                }
            }
            catch {
                $lastError = $_
            }
        }
    }

    $message = if ($lastError) { Get-ExceptionText -ErrorRecord $lastError } else { 'The requested distribution-group settings could not be verified.' }
    Write-AuditRecord -Action 'ConfigureCreatedRecipient' -Target $Target -Permission 'DistributionGroupSettings' -PreviousState 'CreationDefaults' -RequestedState 'Configured' -Result 'FailedVerification' -Verified $false -CorrelationId $correlationId -Details $details -ErrorMessage $message
    Write-Warning ("The distribution group was created, but one or more settings failed: {0}" -f $message)
    return $false
}
function Invoke-CreateSharedMailboxWizard {
    Write-Host ''
    Write-Host 'Create shared mailbox' -ForegroundColor Cyan
    Write-Host 'This creates a cloud-managed Exchange Online object.' -ForegroundColor Yellow

    $displayName = Read-RequiredText -Prompt 'Display name' -MaximumLength 256
    $primarySmtpAddress = Read-NewPrimarySmtpAddress
    if (-not $primarySmtpAddress) { return $null }
    $alias = Read-NewRecipientAlias -PrimarySmtpAddress $primarySmtpAddress
    $notes = Read-Host 'Description/notes (optional)'
    $hidden = Confirm-Action -Prompt 'Hide this shared mailbox from address lists?' -Default No
    $name = $alias

    Assert-NewRecipientIdentityAvailable -PrimarySmtpAddress $primarySmtpAddress -Alias $alias -Name $name

    Write-Host ''
    [pscustomobject]@{
        ObjectType        = 'SharedMailbox'
        DisplayName       = $displayName
        ExchangeName      = $name
        Alias             = $alias
        PrimarySmtpAddress = $primarySmtpAddress
        HiddenFromGAL     = $hidden
        CopySentAsMessagesToSharedMailbox = 'Enabled'
        CopySendOnBehalfMessagesToSharedMailbox = 'Enabled'
        Notes             = $notes
    } | Format-List | Out-Host

    if (-not (Confirm-Action -Prompt 'Create this cloud-managed shared mailbox?' -Default Yes)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return $null
    }

    $provisionalTarget = New-ProvisionalCreationTarget -Type 'SharedMailbox' -DisplayName $displayName -PrimarySmtpAddress $primarySmtpAddress -Alias $alias
    $details = 'Alias={0}; UserPrincipalName=ExchangeManaged; HiddenFromAddressLists={1}; SentItemCopies=SendAs+SendOnBehalf' -f $alias, $hidden
    $createScript = {
        New-Mailbox -Shared -Name $name -DisplayName $displayName -Alias $alias -PrimarySmtpAddress $primarySmtpAddress -Confirm:$false -ErrorAction Stop | Out-Null
    }
    $creationOutput = @(Invoke-ExchangeRecipientCreationSafe -ProvisionalTarget $provisionalTarget -Action 'CreateSharedMailbox' -CreateScript $createScript -Details $details)
    $target = @($creationOutput | Where-Object {
        $null -ne $_ -and
        -not [string]::IsNullOrWhiteSpace((ConvertTo-PlainString (Get-SafeProperty $_ 'DisplayName'))) -and
        -not [string]::IsNullOrWhiteSpace((ConvertTo-PlainString (Get-SafeProperty $_ 'PrimarySmtpAddress')))
    } | Select-Object -Last 1)
    if ($target.Count -eq 0) {
        throw 'Exchange reported successful creation, but the verified shared-mailbox object was not returned.'
    }
    $target = $target[0]
    Set-CreatedSharedMailboxSettingsSafe -Target $target -Notes $notes -HiddenFromAddressLists $hidden | Out-Null
    try {
        Set-SharedMailboxSentItemCopiesSafe -Target $target -SendAsEnabled $true -SendOnBehalfEnabled $true | Out-Null
    }
    catch {
        Write-Warning ("The shared mailbox was created, but its sent-item copy defaults could not be enabled: {0}" -f (Get-ExceptionText -ErrorRecord $_))
    }

    # Return one freshly normalised recipient object. Optional configuration
    # helpers must never contaminate the creation wizard's pipeline output.
    try {
        $verifiedTarget = Resolve-ExchangeTargetObject -Identity $primarySmtpAddress -ExactOnly
        if ($verifiedTarget -and -not [string]::IsNullOrWhiteSpace((ConvertTo-PlainString (Get-SafeProperty $verifiedTarget 'DisplayName')))) {
            return $verifiedTarget
        }
    }
    catch {
        Write-Warning ("The mailbox was created, but its final management-menu refresh was delayed: {0}" -f (Get-ExceptionText $_))
    }
    return $target
}
function Invoke-CreateDistributionGroupWizard {
    param(
        [ValidateSet('Distribution', 'Security')]
        [string]$GroupType = 'Distribution'
    )

    $isSecurityGroup = $GroupType -eq 'Security'
    $groupLabel = if ($isSecurityGroup) { 'mail-enabled security group' } else { 'distribution group' }
    $objectType = if ($isSecurityGroup) { 'MailEnabledSecurityGroup' } else { 'DistributionGroup' }
    $recipientType = if ($isSecurityGroup) { 'MailUniversalSecurityGroup' } else { 'MailUniversalDistributionGroup' }
    $creationAction = if ($isSecurityGroup) { 'CreateMailEnabledSecurityGroup' } else { 'CreateDistributionGroup' }

    Write-Host ''
    Write-Host ("Create {0}" -f $groupLabel) -ForegroundColor Cyan
    Write-Host 'This creates a cloud-managed Exchange Online object.' -ForegroundColor Yellow
    if ($isSecurityGroup) {
        Write-Host 'This group can be assigned permissions. Add only appropriate security principals as members.' -ForegroundColor Yellow
    }

    $displayName = Read-RequiredText -Prompt 'Display name' -MaximumLength 256
    $primarySmtpAddress = Read-NewPrimarySmtpAddress
    if (-not $primarySmtpAddress) { return $null }
    $alias = Read-NewRecipientAlias -PrimarySmtpAddress $primarySmtpAddress
    $owners = @(Resolve-DistributionGroupOwners)
    if ($owners.Count -eq 0) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return $null
    }
    $notes = Read-Host 'Description/notes (optional)'
    $allowExternalSenders = Confirm-Action -Prompt 'Allow unauthenticated external senders?' -Default No
    $copyOwnersToMembers = Confirm-Action -Prompt 'Add the owners as group members?' -Default No
    $name = $alias

    Assert-NewRecipientIdentityAvailable -PrimarySmtpAddress $primarySmtpAddress -Alias $alias -Name $name

    $ownerIdentities = @($owners | ForEach-Object { $_.Identity })
    Write-Host ''
    [pscustomobject]@{
        ObjectType           = $objectType
        GroupType            = $GroupType
        DisplayName          = $displayName
        ExchangeName         = $name
        Alias                = $alias
        PrimarySmtpAddress   = $primarySmtpAddress
        Owners               = $ownerIdentities -join ', '
        AddOwnersAsMembers   = $copyOwnersToMembers
        AllowExternalSenders = $allowExternalSenders
        MemberJoin           = 'Closed'
        MemberDepart         = 'Closed'
        Notes                = $notes
    } | Format-List | Out-Host

    if (-not (Confirm-Action -Prompt ("Create this cloud-managed {0}?" -f $groupLabel) -Default Yes)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return $null
    }

    $requireAuthentication = -not $allowExternalSenders
    $provisionalTarget = New-ProvisionalCreationTarget -Type $recipientType -DisplayName $displayName -PrimarySmtpAddress $primarySmtpAddress -Alias $alias
    $details = 'GroupType={0}; Alias={1}; Owners={2}; AllowExternalSenders={3}; CopyOwnersToMembers={4}' -f $GroupType, $alias, ($ownerIdentities -join ','), $allowExternalSenders, $copyOwnersToMembers
    $createScript = {
        $parameters = @{
            Name                               = $name
            DisplayName                        = $displayName
            Alias                              = $alias
            PrimarySmtpAddress                 = $primarySmtpAddress
            Type                               = $GroupType
            ManagedBy                          = $ownerIdentities
            MemberJoinRestriction              = 'Closed'
            MemberDepartRestriction            = 'Closed'
            RequireSenderAuthenticationEnabled = $requireAuthentication
            Confirm                            = $false
            ErrorAction                        = 'Stop'
        }
        if (-not [string]::IsNullOrWhiteSpace($notes)) {
            $parameters['Notes'] = $notes
        }
        if ($copyOwnersToMembers) {
            $parameters['CopyOwnerToMember'] = $true
        }
        New-DistributionGroup @parameters | Out-Null
    }

    $target = Invoke-ExchangeRecipientCreationSafe -ProvisionalTarget $provisionalTarget -Action $creationAction -CreateScript $createScript -Details $details
    Set-CreatedDistributionGroupSettingsSafe -Target $target -Owners $owners -Notes $notes -AllowExternalSenders $allowExternalSenders | Out-Null

    if ($copyOwnersToMembers) {
        foreach ($owner in $owners) {
            try {
                Set-ExchangeGroupMemberSafe -Target $target -Subject $owner -Present $true | Out-Null
            }
            catch {
                Write-Warning ("The {0} was created, but owner {1} could not be confirmed as a member: {2}" -f $groupLabel, $owner.Identity, (Get-ExceptionText $_))
            }
        }
    }

    return $target
}
function Read-MailboxPermissionSelection {
    Write-Host ''
    Write-Host 'Mailbox permissions' -ForegroundColor Cyan
    Write-Host '[1] Full Access'
    Write-Host '[2] Send As'
    Write-Host '[3] Send on Behalf'
    Write-Host '[4] Full Access + Send As'
    Write-Host '[5] All three permissions'
    Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Cancel'

    while ($true) {
        switch (Read-Host 'Permission selection') {
            '1' { return @('FullAccess') }
            '2' { return @('SendAs') }
            '3' { return @('SendOnBehalf') }
            '4' { return @('FullAccess', 'SendAs') }
            '5' { return @('FullAccess', 'SendAs', 'SendOnBehalf') }
            '0' { return @() }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            default { Write-Warning 'Enter 0, 1, 2, 3, 4, or 5.' }
        }
    }
}
function Invoke-MailboxPermissionUserChange {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$Present
    )

    $userIdentity = Read-Host 'User name, alias, email address, UPN, or object ID'
    if ([string]::IsNullOrWhiteSpace($userIdentity)) { return }

    $subject = Resolve-ExchangeUser -Identity $userIdentity.Trim()
    if (-not $subject) { return }
    Write-Host ("Resolved user: {0} <{1}>" -f $subject.DisplayName, $subject.Identity) -ForegroundColor Cyan
    $permissions = @(Read-MailboxPermissionSelection)
    if ($permissions.Count -eq 0) { return }

    $verb = if ($Present) { 'grant' } else { 'revoke' }
    $confirmationDefault = if ($Present) { 'Yes' } else { 'No' }
    if (-not (Confirm-Action -Prompt ("Confirm {0} of {1} for {2} on {3}?" -f $verb, ($permissions -join ', '), $subject.Identity, $Target.Identity) -Default $confirmationDefault)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return
    }

    $autoMapping = $true
    if ($Present -and ($permissions -contains 'FullAccess')) {
        $autoMapping = Confirm-Action -Prompt 'Enable Outlook auto-mapping for Full Access?' -Default Yes
    }

    try {
        $null = @(Set-MailboxPermissionsSafe -Target $Target -Subject $subject -Permissions $permissions -Present $Present -AutoMapping $autoMapping)
    }
    catch {
        Write-Host ("Mailbox permission operation failed for {0}: {1}" -f $subject.Identity, (Get-ExceptionText $_)) -ForegroundColor Red
    }
}
function Read-CalendarPermissionSelection {
    Write-Host ''
    Write-Host 'Primary-calendar permission level' -ForegroundColor Cyan
    Write-Host '[1] Availability Only'
    Write-Host '[2] Limited Details'
    Write-Host '[3] Reviewer'
    Write-Host '[4] Contributor'
    Write-Host '[5] Non-Editing Author'
    Write-Host '[6] Author'
    Write-Host '[7] Publishing Author'
    Write-Host '[8] Editor'
    Write-Host '[9] Publishing Editor'
    Write-Host '[10] Owner'
    Write-Host '[11] Delegate (Editor + meeting requests)'
    Write-Host '[12] Delegate + view private items'
    Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Cancel'

    while ($true) {
        switch (Read-Host 'Calendar permission selection') {
            '1' { return [pscustomobject]@{ AccessRights = 'AvailabilityOnly'; SharingPermissionFlags = @(); Label = 'AvailabilityOnly' } }
            '2' { return [pscustomobject]@{ AccessRights = 'LimitedDetails'; SharingPermissionFlags = @(); Label = 'LimitedDetails' } }
            '3' { return [pscustomobject]@{ AccessRights = 'Reviewer'; SharingPermissionFlags = @(); Label = 'Reviewer' } }
            '4' { return [pscustomobject]@{ AccessRights = 'Contributor'; SharingPermissionFlags = @(); Label = 'Contributor' } }
            '5' { return [pscustomobject]@{ AccessRights = 'NonEditingAuthor'; SharingPermissionFlags = @(); Label = 'NonEditingAuthor' } }
            '6' { return [pscustomobject]@{ AccessRights = 'Author'; SharingPermissionFlags = @(); Label = 'Author' } }
            '7' { return [pscustomobject]@{ AccessRights = 'PublishingAuthor'; SharingPermissionFlags = @(); Label = 'PublishingAuthor' } }
            '8' { return [pscustomobject]@{ AccessRights = 'Editor'; SharingPermissionFlags = @(); Label = 'Editor' } }
            '9' { return [pscustomobject]@{ AccessRights = 'PublishingEditor'; SharingPermissionFlags = @(); Label = 'PublishingEditor' } }
            '10' { return [pscustomobject]@{ AccessRights = 'Owner'; SharingPermissionFlags = @(); Label = 'Owner' } }
            '11' { return [pscustomobject]@{ AccessRights = 'Editor'; SharingPermissionFlags = @('Delegate'); Label = 'Delegate' } }
            '12' { return [pscustomobject]@{ AccessRights = 'Editor'; SharingPermissionFlags = @('Delegate', 'CanViewPrivateItems'); Label = 'Delegate + CanViewPrivateItems' } }
            '0' { return $null }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            default { Write-Warning 'Enter a number from 0 through 12.' }
        }
    }
}
function Invoke-CalendarPermissionUserChange {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$Present
    )

    $userIdentity = Read-Host 'User name, alias, email address, UPN, or object ID'
    if ([string]::IsNullOrWhiteSpace($userIdentity)) { return }

    $subject = Resolve-ExchangeUser -Identity $userIdentity.Trim()
    if (-not $subject) { return }
    if ($subject.ObjectId -and $Target.ObjectId -and ($subject.ObjectId -eq $Target.ObjectId)) {
        throw 'The mailbox owner cannot be added as a separate permission entry on their own primary calendar.'
    }

    Write-Host ("Resolved user: {0} <{1}>" -f $subject.DisplayName, $subject.Identity) -ForegroundColor Cyan
    if ($Present) {
        $selection = Read-CalendarPermissionSelection
        if (-not $selection) { return }

        if (-not (Confirm-Action -Prompt ("Confirm add or update of calendar permission {0} for {1} on {2}?" -f $selection.Label, $subject.Identity, $Target.Identity) -Default Yes)) {
            Write-Host 'Cancelled.' -ForegroundColor Yellow
            return
        }

        Set-CalendarPermissionSafe -Target $Target -Subject $subject -Present $true -AccessRights $selection.AccessRights -SharingPermissionFlags $selection.SharingPermissionFlags
    }
    else {
        if (-not (Confirm-Action -Prompt ("Confirm removal of all primary calendar permissions for {0} on {1}?" -f $subject.Identity, $Target.Identity) -Default No)) {
            Write-Host 'Cancelled.' -ForegroundColor Yellow
            return
        }

        Set-CalendarPermissionSafe -Target $Target -Subject $subject -Present $false
    }
}
function Get-MailboxForwardingSummary {
    param($Mailbox)
    $address = ConvertTo-PlainString (Get-SafeProperty $Mailbox 'ForwardingAddress')
    $smtpAddress = ConvertTo-PlainString (Get-SafeProperty $Mailbox 'ForwardingSmtpAddress')
    $source = 'None'
    $destination = ''
    $warningText = ''
    if ($address) {
        $source = 'ForwardingAddress'
        $destination = $address
        try {
            $reference = ConvertTo-PlainString (Get-SafeProperty (Get-SafeProperty $Mailbox 'ForwardingAddress') 'DistinguishedName')
            if (-not $reference) { $reference = $address }
            $resolved = Get-ExactExchangeRecipient -Identity $reference -Live
            $smtp = ConvertTo-PlainString (Get-SafeProperty $resolved 'PrimarySmtpAddress')
            if ($smtp) { $destination = $smtp }
            else { $warningText = 'The configured internal forwarding reference did not resolve to a unique SMTP address.' }
        }
        catch { $warningText = 'The configured internal forwarding reference could not be read: ' + (Protect-EvidenceError (Get-ExceptionText $_)) }
    }
    elseif ($smtpAddress) {
        $source = 'ForwardingSmtpAddress'
        $destination = $smtpAddress
    }
    elseif (-not $Mailbox -or -not $Mailbox.PSObject.Properties['ForwardingAddress'] -or
        -not $Mailbox.PSObject.Properties['ForwardingSmtpAddress']) {
        $source = 'Unknown'
        $warningText = 'Exchange did not expose both forwarding properties.'
    }
    return [pscustomobject][ordered]@{
        ForwardingAddress = $address; ForwardingSmtpAddress = $smtpAddress; ForwardingSource = $source
        ForwardingDestination = $destination
        DeliverToMailboxAndForward = Get-SafeProperty $Mailbox 'DeliverToMailboxAndForward'
        Warning = $warningText
    }
}
function Get-RecipientInspectorData {
    param([Parameter(Mandatory = $true)]$Target)

    $recipient = $null
    $statistics = $null
    $archiveStatistics = $null
    $automaticReplies = $null
    $regionalConfiguration = $null
    $collectionWarnings = New-Object System.Collections.ArrayList

    switch ($Target.Type) {
        { $_ -in @('UserMailbox', 'SharedMailbox') } {
            $recipient = Invoke-ReadWithRetry -Operation 'Read mailbox configuration' -ScriptBlock {
                Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
            }
            try {
                $statistics = Invoke-ReadWithRetry -Operation 'Read mailbox statistics' -ScriptBlock {
                    Get-EXOMailboxStatistics -Identity $Target.Identity -ErrorAction Stop
                }
            }
            catch {
                $warningText = "Mailbox statistics could not be read: {0}" -f (Get-ExceptionText -ErrorRecord $_)
                Write-Warning $warningText
                [void]$collectionWarnings.Add($warningText)
            }
            try {
                if ((ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'ArchiveStatus')) -eq 'Active') {
                    $archiveStatistics = Invoke-ReadWithRetry -Operation 'Read archive mailbox statistics' -ScriptBlock {
                        Get-EXOMailboxStatistics -Identity $Target.Identity -Archive -ErrorAction Stop
                    }
                }
            }
            catch {
                $warningText = "Archive mailbox statistics could not be read: {0}" -f (Get-ExceptionText -ErrorRecord $_)
                Write-Warning $warningText
                [void]$collectionWarnings.Add($warningText)
            }
            try {
                $automaticReplies = Invoke-ReadWithRetry -Operation 'Read automatic-reply configuration' -ScriptBlock {
                    Get-MailboxAutoReplyConfiguration -Identity $Target.Identity -ErrorAction Stop
                }
            }
            catch {
                $warningText = "Automatic-reply configuration could not be read: {0}" -f (Get-ExceptionText -ErrorRecord $_)
                Write-Warning $warningText
                [void]$collectionWarnings.Add($warningText)
            }
            try {
                $regionalConfiguration = Invoke-ReadWithRetry -Operation 'Read mailbox regional configuration' -ScriptBlock {
                    Get-MailboxRegionalConfiguration -Identity $Target.Identity -ErrorAction Stop
                }
            }
            catch {
                $warningText = "Mailbox regional configuration could not be read: {0}" -f (Get-ExceptionText -ErrorRecord $_)
                Write-Warning $warningText
                [void]$collectionWarnings.Add($warningText)
            }
        }
        { $_ -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup') } {
            $recipient = Invoke-ReadWithRetry -Operation 'Read Exchange group configuration' -ScriptBlock {
                Get-DistributionGroup -Identity $Target.Identity -ErrorAction Stop
            }
        }
        'MailUser' {
            $recipient = Invoke-ReadWithRetry -Operation 'Read mail-user configuration' -ScriptBlock {
                Get-MailUser -Identity $Target.Identity -ErrorAction Stop
            }
        }
        'MailContact' {
            $recipient = Invoke-ReadWithRetry -Operation 'Read mail-contact configuration' -ScriptBlock {
                Get-MailContact -Identity $Target.Identity -ErrorAction Stop
            }
        }
        default {
            throw ("Recipient inspection is not supported for type '{0}'." -f $Target.Type)
        }
    }

    $isMailbox = $Target.Type -in @('UserMailbox', 'SharedMailbox')
    $forwarding = if ($isMailbox) { Get-MailboxForwardingSummary -Mailbox $recipient }
    if ($forwarding -and $forwarding.Warning) {
        Write-Warning $forwarding.Warning
        [void]$collectionWarnings.Add($forwarding.Warning)
    }
    $autoReplyState = ConvertTo-PlainString (Get-SafeProperty -InputObject $automaticReplies -Name 'AutoReplyState')
    $isDirSynced = Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'IsDirSynced' -DefaultValue $false)
    $isSharedMailbox = $Target.Type -eq 'SharedMailbox'
    $isExchangeGroup = $Target.Type -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup')

    return [pscustomobject][ordered]@{
        DisplayName                          = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'DisplayName' -DefaultValue $Target.DisplayName)
        RecipientTypeDetails                 = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'RecipientTypeDetails' -DefaultValue $Target.Type)
        PrimarySmtpAddress                   = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress' -DefaultValue $Target.PrimarySmtpAddress)
        Alias                                = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'Alias' -DefaultValue $Target.Alias)
        UserPrincipalName                    = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'UserPrincipalName')
        ExternalDirectoryObjectId            = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'ExternalDirectoryObjectId' -DefaultValue $Target.ObjectId)
        WhenCreatedUtc                       = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'WhenCreatedUTC')
        DirectorySynchronized                = $isDirSynced
        HiddenFromAddressLists               = Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'HiddenFromAddressListsEnabled' -DefaultValue $false)
        EmailAddresses                       = ConvertTo-StringList (Get-SafeProperty -InputObject $recipient -Name 'EmailAddresses')
        ExternalEmailAddress                 = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'ExternalEmailAddress')
        MailTip                              = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'MailTip')
        MaxSendSize                          = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'MaxSendSize')
        MaxReceiveSize                       = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'MaxReceiveSize')
        RecipientLimits                      = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'RecipientLimits')
        ForwardingDestination                = Get-SafeProperty $forwarding 'ForwardingDestination' ''
        ForwardingAddress                    = Get-SafeProperty $forwarding 'ForwardingAddress' ''
        ForwardingSmtpAddress                = Get-SafeProperty $forwarding 'ForwardingSmtpAddress' ''
        ForwardingSource                     = Get-SafeProperty $forwarding 'ForwardingSource' ''
        DeliverToMailboxAndForward           = Get-SafeProperty $forwarding 'DeliverToMailboxAndForward'
        AutomaticReplyState                  = $autoReplyState
        AutomaticReplyStartLocal             = ConvertTo-PlainString (Get-SafeProperty -InputObject $automaticReplies -Name 'StartTime')
        AutomaticReplyEndLocal               = ConvertTo-PlainString (Get-SafeProperty -InputObject $automaticReplies -Name 'EndTime')
        MailboxLanguage                      = ConvertTo-PlainString (Get-SafeProperty -InputObject $regionalConfiguration -Name 'Language')
        MailboxTimeZone                      = ConvertTo-PlainString (Get-SafeProperty -InputObject $regionalConfiguration -Name 'TimeZone')
        MailboxDateFormat                    = ConvertTo-PlainString (Get-SafeProperty -InputObject $regionalConfiguration -Name 'DateFormat')
        MailboxTimeFormat                    = ConvertTo-PlainString (Get-SafeProperty -InputObject $regionalConfiguration -Name 'TimeFormat')
        ArchiveStatus                        = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'ArchiveStatus')
        ArchiveTotalItemSize                 = ConvertTo-PlainString (Get-SafeProperty -InputObject $archiveStatistics -Name 'TotalItemSize')
        ArchiveItemCount                     = ConvertTo-PlainString (Get-SafeProperty -InputObject $archiveStatistics -Name 'ItemCount')
        RetentionPolicy                      = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'RetentionPolicy')
        LitigationHoldEnabled                = if ($isMailbox) { Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'LitigationHoldEnabled' -DefaultValue $false) } else { '' }
        RetentionHoldEnabled                 = if ($isMailbox) { Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'RetentionHoldEnabled' -DefaultValue $false) } else { '' }
        SingleItemRecoveryEnabled            = if ($isMailbox) { Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'SingleItemRecoveryEnabled' -DefaultValue $false) } else { '' }
        IssueWarningQuota                    = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'IssueWarningQuota')
        ProhibitSendQuota                    = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'ProhibitSendQuota')
        ProhibitSendReceiveQuota             = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'ProhibitSendReceiveQuota')
        TotalItemSize                        = ConvertTo-PlainString (Get-SafeProperty -InputObject $statistics -Name 'TotalItemSize')
        ItemCount                            = ConvertTo-PlainString (Get-SafeProperty -InputObject $statistics -Name 'ItemCount')
        TotalDeletedItemSize                 = ConvertTo-PlainString (Get-SafeProperty -InputObject $statistics -Name 'TotalDeletedItemSize')
        DeletedItemCount                     = ConvertTo-PlainString (Get-SafeProperty -InputObject $statistics -Name 'DeletedItemCount')
        LastLogonTime                        = ConvertTo-PlainString (Get-SafeProperty -InputObject $statistics -Name 'LastLogonTime')
        StorageLimitStatus                   = ConvertTo-PlainString (Get-SafeProperty -InputObject $statistics -Name 'StorageLimitStatus')
        CopySentAsToSharedMailbox            = if ($isSharedMailbox) { Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'MessageCopyForSentAsEnabled' -DefaultValue $false) } else { '' }
        CopySendOnBehalfToSharedMailbox      = if ($isSharedMailbox) { Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'MessageCopyForSendOnBehalfEnabled' -DefaultValue $false) } else { '' }
        RequireAuthenticatedSenders          = if ($isExchangeGroup) { Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'RequireSenderAuthenticationEnabled' -DefaultValue $false) } else { '' }
        MemberJoinRestriction                = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'MemberJoinRestriction')
        MemberDepartRestriction              = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'MemberDepartRestriction')
        GroupOwners                          = ConvertTo-StringList (Get-SafeProperty -InputObject $recipient -Name 'ManagedBy')
        GroupMemberCount                     = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'MemberCount')
        CollectionComplete                   = ($collectionWarnings.Count -eq 0)
        CollectionWarnings                   = ConvertTo-StringList $collectionWarnings
        InspectedAtLocal                     = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
        InspectedAtUtc                       = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
    }
}
function Show-RecipientInspector {
    param([Parameter(Mandatory = $true)]$Target)

    Write-Host ''
    Write-Host 'Recipient and mailbox inspector' -ForegroundColor Cyan
    $data = Get-RecipientInspectorData -Target $Target
    $data | Format-List | Out-Host
    $result = if ($data.CollectionComplete) { 'Success' } else { 'PartialSuccess' }
    Write-AuditRecord -Action 'ViewRecipientInspector' -Target $Target -Result $result -Verified $data.CollectionComplete -Details ("DirectorySynchronized={0}; HiddenFromAddressLists={1}; CollectionWarnings={2}" -f $data.DirectorySynchronized, $data.HiddenFromAddressLists, $data.CollectionWarnings)
    return $data
}
function Export-RecipientInspector {
    param([Parameter(Mandatory = $true)]$Target)

    Initialize-OutputDirectories
    $safeName = ConvertTo-SafeFileName -Value $Target.Identity
    $path = Join-Path $script:ExportDirectory ('RecipientInspector-{0}-{1}.csv' -f $safeName, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    try {
        $data = Get-RecipientInspectorData -Target $Target
        $data | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
        $result = if ($data.CollectionComplete) { 'Success' } else { 'PartialSuccess' }
        Write-AuditRecord -Action 'ExportRecipientInspector' -Target $Target -Result $result -Verified $data.CollectionComplete -Details ("Path={0}; CollectionWarnings={1}" -f $path, $data.CollectionWarnings)
        Write-Host ("Inspector export created: {0}" -f $path) -ForegroundColor Green
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        Write-AuditRecord -Action 'ExportRecipientInspector' -Target $Target -Result 'Failed' -Verified $false -Details $path -ErrorMessage $message
        throw
    }
}
function Get-AddressManagementRecipient {
    param([Parameter(Mandatory = $true)]$Target)

    switch ($Target.Type) {
        { $_ -in @('UserMailbox', 'SharedMailbox') } {
            return (Invoke-ReadWithRetry -Operation 'Read mailbox email addresses' -ScriptBlock {
                Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
            })
        }
        { $_ -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup') } {
            return (Invoke-ReadWithRetry -Operation 'Read group email addresses' -ScriptBlock {
                Get-DistributionGroup -Identity $Target.Identity -ErrorAction Stop
            })
        }
        'MailUser' {
            return (Invoke-ReadWithRetry -Operation 'Read mail-user email addresses' -ScriptBlock {
                Get-MailUser -Identity $Target.Identity -ErrorAction Stop
            })
        }
        'MailContact' {
            return (Invoke-ReadWithRetry -Operation 'Read mail-contact email addresses' -ScriptBlock {
                Get-MailContact -Identity $Target.Identity -ErrorAction Stop
            })
        }
        default {
            throw ("Email-address management is not supported for recipient type '{0}'." -f $Target.Type)
        }
    }
}
function Assert-CloudManagedAddressRecipient {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Recipient
    )

    if ($Target.Type -eq 'UserMailbox') {
        throw 'Exchange Online writes for user mailboxes are disabled because user attributes are authoritative in on-premises Active Directory.'
    }

    $isDirSynced = Test-BooleanTrue (Get-SafeProperty -InputObject $Recipient -Name 'IsDirSynced' -DefaultValue $false)
    $onPremisesSyncEnabled = Test-BooleanTrue (Get-SafeProperty -InputObject $Recipient -Name 'OnPremisesSyncEnabled' -DefaultValue $false)
    if ($isDirSynced -or $onPremisesSyncEnabled) {
        throw 'This recipient is synchronized from on-premises Active Directory. Make this change at the authoritative on-premises source.'
    }
}
function Get-NormalizedProxyAddresses {
    param([Parameter(Mandatory = $true)]$Recipient)

    return @((Get-SafeProperty -InputObject $Recipient -Name 'EmailAddresses') | ForEach-Object {
        (ConvertTo-PlainString $_).Trim()
    } | Where-Object { $_ })
}
function Show-RecipientEmailAddresses {
    param([Parameter(Mandatory = $true)]$Target)

    $recipient = Get-AddressManagementRecipient -Target $Target
    $addresses = @(Get-NormalizedProxyAddresses -Recipient $recipient | Sort-Object {
        if ($_ -cmatch '^SMTP:') { 0 }
        elseif ($_ -match '^(?i)smtp:') { 1 }
        elseif ($_ -match '^(?i)x500:') { 2 }
        else { 3 }
    }, { $_ })

    Write-Host ''
    Write-Host 'Email addresses' -ForegroundColor Cyan
    Write-Host ("Primary SMTP : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')))
    Write-Host ("Source       : {0}" -f $(if ((Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'IsDirSynced' -DefaultValue $false))) { 'On-premises synchronized' } else { 'Cloud-managed' }))
    Write-Host ''
    if ($addresses.Count -eq 0) {
        Write-Host 'No proxy addresses were returned.' -ForegroundColor Yellow
    }
    else {
        for ($index = 0; $index -lt $addresses.Count; $index++) {
            Write-Host ("[{0}] {1}" -f ($index + 1), $addresses[$index])
        }
    }
}
function Read-ValidatedSmtpAddress {
    param([Parameter(Mandatory = $true)][string]$Prompt)

    while ($true) {
        $value = (Read-Host $Prompt).Trim()
        if ($value -eq '0') { return '' }
        if (-not (Test-MessageTraceSmtpAddress -Value $value)) {
            Write-Warning 'Enter one complete SMTP address such as shared-mailbox@example.com, or 0 to cancel.'
            continue
        }

        $domain = ($value -split '@', 2)[1]
        $acceptedDomains = @(Get-AcceptedSmtpDomains)
        if (-not ($acceptedDomains | Where-Object { $_.DomainName -ieq $domain })) {
            Write-Warning ("The domain '{0}' is not an accepted Exchange Online domain." -f $domain)
            continue
        }
        return $value.ToLowerInvariant()
    }
}
function Assert-SmtpAddressAvailable {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][string]$SmtpAddress
    )

    $literal = Escape-ExchangeFilterLiteral -Value ('smtp:' + $SmtpAddress)
    $matches = @(Invoke-ReadWithRetry -Operation 'Check SMTP-address uniqueness' -ScriptBlock {
        Get-EXORecipient -Filter "EmailAddresses -eq '$literal'" -ResultSize Unlimited -Properties DisplayName, Alias, PrimarySmtpAddress, RecipientTypeDetails, ExternalDirectoryObjectId -ErrorAction Stop
    })
    $otherMatches = @($matches | Where-Object {
        $objectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'ExternalDirectoryObjectId')
        -not ($Target.ObjectId -and $objectId -and $Target.ObjectId -eq $objectId)
    })
    if ($otherMatches.Count -gt 0) {
        Write-Host ''
        Write-Host 'Address change blocked because the SMTP address is already assigned:' -ForegroundColor Red
        $otherMatches | Select-Object DisplayName, PrimarySmtpAddress, Alias, RecipientTypeDetails, ExternalDirectoryObjectId | Format-Table -AutoSize | Out-Host
        throw ("SMTP address '{0}' is already in use." -f $SmtpAddress)
    }
}
function Invoke-SetRecipientEmailAddresses {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [string]$AddProxyAddress = '',
        [string]$RemoveProxyAddress = '',
        [string]$PrimarySmtpAddress = ''
    )

    $parameters = @{ Identity = $Target.Identity; ErrorAction = 'Stop' }
    if ($AddProxyAddress) {
        $parameters.EmailAddresses = @{ Add = $AddProxyAddress }
    }
    elseif ($RemoveProxyAddress) {
        $parameters.EmailAddresses = @{ Remove = $RemoveProxyAddress }
    }
    elseif ($PrimarySmtpAddress) {
        $parameters.PrimarySmtpAddress = $PrimarySmtpAddress
    }
    else {
        throw 'No email-address change was supplied.'
    }

    switch ($Target.Type) {
        'SharedMailbox' { Set-Mailbox @parameters }
        { $_ -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup') } {
            $parameters.BypassSecurityGroupManagerCheck = $true
            Set-DistributionGroup @parameters
        }
        'MailUser' { Set-MailUser @parameters }
        'MailContact' { Set-MailContact @parameters }
        default { throw ("Email-address writes are not supported for type '{0}'." -f $Target.Type) }
    }
}
function Test-RecipientEmailAddressState {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [string]$ProxyAddress = '',
        [bool]$ProxyPresent = $false,
        [string]$PrimarySmtpAddress = ''
    )

    $recipient = Get-AddressManagementRecipient -Target $Target
    if ($PrimarySmtpAddress) {
        $currentPrimary = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')
        return ($currentPrimary -ieq $PrimarySmtpAddress)
    }

    $addresses = @(Get-NormalizedProxyAddresses -Recipient $recipient)
    $isPresent = @($addresses | Where-Object { $_ -ieq $ProxyAddress }).Count -gt 0
    return ($isPresent -eq $ProxyPresent)
}
function Update-TargetAfterEmailAddressChange {
    param([Parameter(Mandatory = $true)]$Target)

    $refreshIdentity = if ($Target.ObjectId) { $Target.ObjectId } else { $Target.Identity }
    $recipient = Invoke-ReadWithRetry -Operation 'Refresh changed recipient' -ScriptBlock {
        Get-EXORecipient -Identity $refreshIdentity -Properties $script:ExchangeRecipientSearchProperties -ErrorAction Stop
    }
    $Target.PrimarySmtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')
    $Target.Identity = $Target.PrimarySmtpAddress
    $Target.Alias = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'Alias')
    $Target.Raw = $recipient
    Update-ExchangeRecipientDirectoryCache -Recipient $recipient
}
function Set-RecipientEmailAddressSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][ValidateSet('Add', 'Remove', 'Primary')][string]$Operation,
        [Parameter(Mandatory = $true)][string]$Value
    )

    $recipient = Get-AddressManagementRecipient -Target $Target
    Assert-CloudManagedAddressRecipient -Target $Target -Recipient $recipient
    $correlationId = [guid]::NewGuid().ToString()
    $previousPrimary = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')
    $action = switch ($Operation) {
        'Add' { 'AddRecipientEmailAddress' }
        'Remove' { 'RemoveRecipientEmailAddress' }
        'Primary' { 'SetRecipientPrimarySmtpAddress' }
    }

    if ($Operation -eq 'Primary') {
        if (Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'EmailAddressPolicyEnabled' -DefaultValue $false)) {
            throw 'The recipient is controlled by an email address policy. Disable or change that policy manually before changing the primary SMTP address.'
        }
        $alreadyDesired = Test-RecipientEmailAddressState -Target $Target -PrimarySmtpAddress $Value
        $requestedState = $Value
        $previousState = $previousPrimary
    }
    else {
        $desiredPresent = ($Operation -eq 'Add')
        $alreadyDesired = Test-RecipientEmailAddressState -Target $Target -ProxyAddress $Value -ProxyPresent $desiredPresent
        $requestedState = if ($desiredPresent) { 'Present' } else { 'Absent' }
        $previousState = if ($desiredPresent) { 'Absent' } else { 'Present' }
    }

    if ($alreadyDesired) {
        Write-Host 'No change required; the requested email-address state is already present.' -ForegroundColor Yellow
        Write-AuditRecord -Action $action -Target $Target -Permission 'EmailAddresses' -PreviousState $previousState -RequestedState $requestedState -Result 'NoChange' -Verified $true -CorrelationId $correlationId -Details $Value
        return
    }

    $lastError = $null
    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        $freshRecipient = Get-AddressManagementRecipient -Target $Target
        Assert-CloudManagedAddressRecipient -Target $Target -Recipient $freshRecipient
        if ($attempt -gt 1) {
            $verified = if ($Operation -eq 'Primary') {
                Test-RecipientEmailAddressState -Target $Target -PrimarySmtpAddress $Value
            }
            else {
                Test-RecipientEmailAddressState -Target $Target -ProxyAddress $Value -ProxyPresent ($Operation -eq 'Add')
            }
            if ($verified) {
                Update-TargetAfterEmailAddressChange -Target $Target
                Write-AuditRecord -Action $action -Target $Target -Permission 'EmailAddresses' -PreviousState $previousState -RequestedState $requestedState -Result 'SuccessAfterVerification' -Verified $true -CorrelationId $correlationId -Details $Value
                Write-Host 'Email-address change completed and verified.' -ForegroundColor Green
                return
            }
        }

        try {
            if ($Operation -eq 'Add') {
                Invoke-SetRecipientEmailAddresses -Target $Target -AddProxyAddress $Value
            }
            elseif ($Operation -eq 'Remove') {
                Invoke-SetRecipientEmailAddresses -Target $Target -RemoveProxyAddress $Value
            }
            else {
                Invoke-SetRecipientEmailAddresses -Target $Target -PrimarySmtpAddress $Value
            }
            $lastError = $null
        }
        catch {
            $lastError = $_
            if (-not (Test-TransientError -ErrorRecord $_)) {
                Start-Sleep -Seconds 2
                $verifiedAfterError = if ($Operation -eq 'Primary') {
                    Test-RecipientEmailAddressState -Target $Target -PrimarySmtpAddress $Value
                }
                else {
                    Test-RecipientEmailAddressState -Target $Target -ProxyAddress $Value -ProxyPresent ($Operation -eq 'Add')
                }
                if (-not $verifiedAfterError) {
                    $message = Get-ExceptionText -ErrorRecord $lastError
                    Write-AuditRecord -Action $action -Target $Target -Permission 'EmailAddresses' -PreviousState $previousState -RequestedState $requestedState -Result 'Failed' -Verified $false -CorrelationId $correlationId -Details $Value -ErrorMessage $message
                    throw $lastError
                }
            }
        }

        foreach ($delay in @(2, 4, 8)) {
            Start-Sleep -Seconds $delay
            $verified = if ($Operation -eq 'Primary') {
                Test-RecipientEmailAddressState -Target $Target -PrimarySmtpAddress $Value
            }
            else {
                Test-RecipientEmailAddressState -Target $Target -ProxyAddress $Value -ProxyPresent ($Operation -eq 'Add')
            }
            if ($verified) {
                Update-TargetAfterEmailAddressChange -Target $Target
                $result = if ($lastError) { 'SuccessAfterVerification' } else { 'Success' }
                Write-AuditRecord -Action $action -Target $Target -Permission 'EmailAddresses' -PreviousState $previousState -RequestedState $requestedState -Result $result -Verified $true -CorrelationId $correlationId -Details $Value
                Write-Host 'Email-address change completed and verified.' -ForegroundColor Green
                return
            }
        }
    }

    $message = if ($lastError) { Get-ExceptionText -ErrorRecord $lastError } else { 'The requested email-address state could not be verified.' }
    Write-AuditRecord -Action $action -Target $Target -Permission 'EmailAddresses' -PreviousState $previousState -RequestedState $requestedState -Result 'FailedVerification' -Verified $false -CorrelationId $correlationId -Details $Value -ErrorMessage $message
    throw $message
}
function Read-X500ProxyAddress {
    param([Parameter(Mandatory = $true)][string]$Prompt)

    while ($true) {
        $value = (Read-Host $Prompt).Trim()
        if ($value -eq '0') { return '' }
        if ($value -match '^(?i)x500:') {
            $value = $value.Substring(5)
        }
        if (-not $value -or $value -notmatch '^/') {
            Write-Warning 'Enter an X500 distinguished address beginning with /, or 0 to cancel.'
            continue
        }
        return ('X500:' + $value)
    }
}
function Invoke-RecipientEmailAddressMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        $recipient = Get-AddressManagementRecipient -Target $Target
        $isSynced = ((Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'IsDirSynced' -DefaultValue $false)) -or (Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'OnPremisesSyncEnabled' -DefaultValue $false)))
        Write-Host 'Email address management' -ForegroundColor Cyan
        Write-Host ("Source of authority: {0}" -f $(if ($isSynced) { 'On-premises Active Directory (read-only here)' } else { 'Exchange Online' })) -ForegroundColor Gray
        Write-Host ''
        Write-Host '[1] View email addresses'
        Write-Host '[2] Add SMTP alias'
        Write-Host '[3] Remove SMTP alias'
        Write-Host '[4] Change primary SMTP address'
        Write-Host '[5] Add X500 address'
        Write-Host '[6] Remove X500 address'
        Show-ToolkitNavigationOptions -Service Exchange

        $selection = (Read-Host 'Selection').Trim()
        if ($selection -eq '0') { return }
        if ($selection -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        if ($selection -eq '1') {
            Show-RecipientEmailAddresses -Target $Target
            continue
        }

        Assert-CloudManagedAddressRecipient -Target $Target -Recipient $recipient
        switch ($selection) {
            '2' {
                $address = Read-ValidatedSmtpAddress -Prompt 'SMTP alias to add (0 to cancel)'
                if (-not $address) { continue }
                Assert-SmtpAddressAvailable -Target $Target -SmtpAddress $address
                if (Confirm-Action -Prompt ("Add SMTP alias {0} to {1}?" -f $address, $Target.Identity) -Default Yes) {
                    Set-RecipientEmailAddressSafe -Target $Target -Operation Add -Value ('smtp:' + $address)
                }
            }
            '3' {
                $address = Read-ValidatedSmtpAddress -Prompt 'SMTP alias to remove (0 to cancel)'
                if (-not $address) { continue }
                $currentPrimary = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')
                if ($currentPrimary -ieq $address) {
                    Write-Warning 'The primary SMTP address cannot be removed. Change the primary address first.'
                    continue
                }
                if (Confirm-Action -Prompt ("Remove SMTP alias {0} from {1}?" -f $address, $Target.Identity) -Default No) {
                    Set-RecipientEmailAddressSafe -Target $Target -Operation Remove -Value ('smtp:' + $address)
                }
            }
            '4' {
                $address = Read-ValidatedSmtpAddress -Prompt 'New primary SMTP address (0 to cancel)'
                if (-not $address) { continue }
                Assert-SmtpAddressAvailable -Target $Target -SmtpAddress $address
                Write-Host ("Current primary SMTP : {0}" -f (ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')))
                Write-Host ("New primary SMTP     : {0}" -f $address)
                Write-Host 'The previous primary SMTP address is expected to remain as a secondary alias.' -ForegroundColor Yellow
                if (Confirm-Action -Prompt ("Change the primary SMTP address for {0}?" -f $Target.Identity) -Default No) {
                    Set-RecipientEmailAddressSafe -Target $Target -Operation Primary -Value $address
                }
            }
            '5' {
                $address = Read-X500ProxyAddress -Prompt 'X500 address to add (0 to cancel)'
                if (-not $address) { continue }
                if (Confirm-Action -Prompt ("Add X500 address to {0}?" -f $Target.Identity) -Default Yes) {
                    Set-RecipientEmailAddressSafe -Target $Target -Operation Add -Value $address
                }
            }
            '6' {
                $address = Read-X500ProxyAddress -Prompt 'X500 address to remove (0 to cancel)'
                if (-not $address) { continue }
                Write-Warning 'Removing an X500 address can cause replies to older messages to fail with an IMCEAEX non-delivery report.'
                if (Confirm-Action -Prompt ("Remove this X500 address from {0}?" -f $Target.Identity) -Default No) {
                    Set-RecipientEmailAddressSafe -Target $Target -Operation Remove -Value $address
                }
            }
            default { Write-Warning 'Enter a number from 0 through 6.' }
        }
    }
}
function Get-RecipientGalState {
    param([Parameter(Mandatory = $true)]$Target)

    $recipient = Get-AddressManagementRecipient -Target $Target
    return [pscustomobject]@{
        IsDirSynced = ((Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'IsDirSynced' -DefaultValue $false)) -or (Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'OnPremisesSyncEnabled' -DefaultValue $false)))
        Hidden      = Test-BooleanTrue (Get-SafeProperty -InputObject $recipient -Name 'HiddenFromAddressListsEnabled' -DefaultValue $false)
        Recipient   = $recipient
    }
}
function Invoke-SetRecipientGalVisibility {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$Hidden
    )

    switch ($Target.Type) {
        'SharedMailbox' {
            Set-Mailbox -Identity $Target.Identity -HiddenFromAddressListsEnabled $Hidden -ErrorAction Stop
        }
        { $_ -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup') } {
            Set-DistributionGroup -Identity $Target.Identity -HiddenFromAddressListsEnabled $Hidden -BypassSecurityGroupManagerCheck -ErrorAction Stop
        }
        'MailUser' {
            Set-MailUser -Identity $Target.Identity -HiddenFromAddressListsEnabled $Hidden -ErrorAction Stop
        }
        'MailContact' {
            Set-MailContact -Identity $Target.Identity -HiddenFromAddressListsEnabled $Hidden -ErrorAction Stop
        }
        'UserMailbox' {
            throw 'GAL visibility changes for user mailboxes are disabled because user attributes are authoritative in on-premises Active Directory.'
        }
        default {
            throw ("GAL visibility writes are not supported for recipient type '{0}'." -f $Target.Type)
        }
    }
}
function Set-RecipientGalVisibilitySafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$Hidden
    )

    $state = Get-RecipientGalState -Target $Target
    Assert-CloudManagedAddressRecipient -Target $Target -Recipient $state.Recipient
    $correlationId = [guid]::NewGuid().ToString()
    $previousState = if ($state.Hidden) { 'Hidden' } else { 'Visible' }
    $requestedState = if ($Hidden) { 'Hidden' } else { 'Visible' }
    if ($state.Hidden -eq $Hidden) {
        Write-Host ("No change required: the recipient is already {0} in address lists." -f $requestedState.ToLowerInvariant()) -ForegroundColor Yellow
        Write-AuditRecord -Action 'SetRecipientGalVisibility' -Target $Target -Permission 'GALVisibility' -PreviousState $previousState -RequestedState $requestedState -Result 'NoChange' -Verified $true -CorrelationId $correlationId
        return
    }

    $lastError = $null
    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        $freshState = Get-RecipientGalState -Target $Target
        Assert-CloudManagedAddressRecipient -Target $Target -Recipient $freshState.Recipient
        if ($freshState.Hidden -eq $Hidden) {
            Write-AuditRecord -Action 'SetRecipientGalVisibility' -Target $Target -Permission 'GALVisibility' -PreviousState $previousState -RequestedState $requestedState -Result 'SuccessAfterVerification' -Verified $true -CorrelationId $correlationId
            Write-Host ("GAL visibility updated and verified: {0}." -f $requestedState) -ForegroundColor Green
            return
        }
        try {
            Invoke-SetRecipientGalVisibility -Target $Target -Hidden $Hidden
            $lastError = $null
        }
        catch {
            $lastError = $_
            if (-not (Test-TransientError -ErrorRecord $_)) {
                Start-Sleep -Seconds 2
                if ((Get-RecipientGalState -Target $Target).Hidden -ne $Hidden) {
                    $message = Get-ExceptionText -ErrorRecord $_
                    Write-AuditRecord -Action 'SetRecipientGalVisibility' -Target $Target -Permission 'GALVisibility' -PreviousState $previousState -RequestedState $requestedState -Result 'Failed' -Verified $false -CorrelationId $correlationId -ErrorMessage $message
                    throw
                }
            }
        }
        foreach ($delay in @(2, 4, 8)) {
            Start-Sleep -Seconds $delay
            if ((Get-RecipientGalState -Target $Target).Hidden -eq $Hidden) {
                $result = if ($lastError) { 'SuccessAfterVerification' } else { 'Success' }
                Write-AuditRecord -Action 'SetRecipientGalVisibility' -Target $Target -Permission 'GALVisibility' -PreviousState $previousState -RequestedState $requestedState -Result $result -Verified $true -CorrelationId $correlationId
                Write-Host ("GAL visibility updated and verified: {0}." -f $requestedState) -ForegroundColor Green
                return
            }
        }
    }

    $message = if ($lastError) { Get-ExceptionText -ErrorRecord $lastError } else { 'The requested GAL visibility could not be verified.' }
    Write-AuditRecord -Action 'SetRecipientGalVisibility' -Target $Target -Permission 'GALVisibility' -PreviousState $previousState -RequestedState $requestedState -Result 'FailedVerification' -Verified $false -CorrelationId $correlationId -ErrorMessage $message
    throw $message
}
function Invoke-RecipientGalMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        $state = Get-RecipientGalState -Target $Target
        Write-Host 'Global Address List visibility' -ForegroundColor Cyan
        Write-Host ("Current setting : {0}" -f $(if ($state.Hidden) { 'Hidden from address lists' } else { 'Visible in address lists' }))
        Write-Host ("Source          : {0}" -f $(if ($state.IsDirSynced) { 'On-premises Active Directory' } else { 'Exchange Online' }))
        Write-Host ''
        Write-Host '[1] Show in address lists'
        Write-Host '[2] Hide from address lists'
        Show-ToolkitNavigationOptions -Service Exchange
        switch ((Read-Host 'Selection').Trim()) {
            '1' {
                if (Confirm-Action -Prompt ("Show {0} in Exchange address lists?" -f $Target.Identity) -Default Yes) {
                    Set-RecipientGalVisibilitySafe -Target $Target -Hidden $false
                }
            }
            '2' {
                if (Confirm-Action -Prompt ("Hide {0} from Exchange address lists?" -f $Target.Identity) -Default No) {
                    Set-RecipientGalVisibilitySafe -Target $Target -Hidden $true
                }
            }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            default { Write-Warning 'Enter 0, 1, or 2.' }
        }
    }
}
function Get-ReverseDelegationIdentityKeys {
    param([Parameter(Mandatory = $true)]$Target)

    $mailbox = Invoke-ReadWithRetry -Operation 'Read delegate identity attributes' -ScriptBlock {
        Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
    }
    $values = @(
        $Target.Identity,
        $Target.PrimarySmtpAddress,
        $Target.ObjectId,
        $Target.Alias,
        (Get-SafeProperty -InputObject $mailbox -Name 'UserPrincipalName'),
        (Get-SafeProperty -InputObject $mailbox -Name 'DistinguishedName'),
        (Get-SafeProperty -InputObject $mailbox -Name 'ExchangeGuid'),
        (Get-SafeProperty -InputObject $mailbox -Name 'Guid'),
        (Get-SafeProperty -InputObject $mailbox -Name 'LegacyExchangeDN'),
        (Get-SafeProperty -InputObject $mailbox -Name 'SamAccountName'),
        (Get-SafeProperty -InputObject $mailbox -Name 'Name')
    )

    $keys = @{}
    foreach ($value in $values) {
        $text = (ConvertTo-PlainString $value).Trim()
        if ($text) {
            $keys[$text.ToLowerInvariant()] = $true
            if ($text -match '\\') {
                $keys[($text -split '\\')[-1].ToLowerInvariant()] = $true
            }
        }
    }
    return $keys
}
function Test-ReverseDelegationIdentityMatch {
    param(
        [Parameter(Mandatory = $true)][AllowNull()]$Value,
        [Parameter(Mandatory = $true)][hashtable]$IdentityKeys
    )

    if ($null -eq $Value) {
        return $false
    }

    foreach ($item in @($Value)) {
        if ($null -eq $item) { continue }
        $text = (ConvertTo-PlainString $item).Trim()
        if (-not $text) { continue }
        $lower = $text.ToLowerInvariant()
        if ($IdentityKeys.ContainsKey($lower)) { return $true }
        if ($text -match '\\' -and $IdentityKeys.ContainsKey((($text -split '\\')[-1]).ToLowerInvariant())) {
            return $true
        }
    }
    return $false
}
function New-ReverseDelegationRow {
    param(
        [Parameter(Mandatory = $true)][string]$AssignmentType,
        [string]$ResourceDisplayName = '',
        [Parameter(Mandatory = $true)][string]$ResourceIdentity,
        [string]$ResourceType = '',
        [string]$AccessRights = '',
        [string]$SharingPermissionFlags = '',
        [string]$Source = 'Exchange'
    )

    return [pscustomobject][ordered]@{
        AssignmentType        = $AssignmentType
        ResourceDisplayName   = $ResourceDisplayName
        ResourceIdentity      = $ResourceIdentity
        ResourceType          = $ResourceType
        AccessRights          = $AccessRights
        SharingPermissionFlags = $SharingPermissionFlags
        Source                = $Source
    }
}
function Get-ReverseDelegationMailboxAssignments {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][hashtable]$IdentityKeys,
        [bool]$IncludeFullAccess = $true
    )

    $rows = New-Object System.Collections.Generic.List[object]
    Write-Host 'Loading the Exchange mailbox directory for reverse access checks...' -ForegroundColor Cyan
    $mailboxes = @(Invoke-ReadWithRetry -Operation 'Read Exchange mailboxes for reverse access search' -ScriptBlock {
        Get-EXOMailbox -ResultSize Unlimited -Properties DisplayName, PrimarySmtpAddress, RecipientTypeDetails, ExternalDirectoryObjectId, GrantSendOnBehalfTo -ErrorAction Stop
    })

    if ($IncludeFullAccess) {
        Write-Host ("Scanning Full Access across {0:N0} mailboxes. Exchange requires each mailbox identity to be checked separately." -f $mailboxes.Count) -ForegroundColor Cyan
        $permissionUserIdentity = if ($Target.ObjectId) { $Target.ObjectId } else { $Target.Identity }
        $fullAccessMatchCount = 0
        for ($index = 0; $index -lt $mailboxes.Count; $index++) {
            $mailbox = $mailboxes[$index]
            $resourceIdentity = ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'PrimarySmtpAddress')
            $resourceObjectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'ExternalDirectoryObjectId')
            if (-not $resourceIdentity -or ($Target.ObjectId -and $resourceObjectId -and $Target.ObjectId -eq $resourceObjectId)) {
                continue
            }

            $percent = if ($mailboxes.Count -gt 0) { [int](($index + 1) * 100 / $mailboxes.Count) } else { 100 }
            Write-Progress -Activity 'Scanning Full Access assignments' -Status ("{0} of {1}: {2}" -f ($index + 1), $mailboxes.Count, $resourceIdentity) -PercentComplete $percent
            try {
                $fullAccessEntries = @(Invoke-ReadWithRetry -Operation ("Read Full Access on {0}" -f $resourceIdentity) -ScriptBlock {
                    Get-EXOMailboxPermission -Identity $resourceIdentity -User $permissionUserIdentity -ResultSize Unlimited -ErrorAction Stop
                })
                foreach ($entry in $fullAccessEntries) {
                    if ((Test-BooleanTrue (Get-SafeProperty -InputObject $entry -Name 'Deny' -DefaultValue $false)) -or
                        (Test-BooleanTrue (Get-SafeProperty -InputObject $entry -Name 'IsInherited' -DefaultValue $false)) -or
                        -not (Test-AccessRight -AccessRights (Get-SafeProperty -InputObject $entry -Name 'AccessRights') -RequiredRight 'FullAccess')) {
                        continue
                    }
                    $rows.Add((New-ReverseDelegationRow `
                        -AssignmentType 'FullAccess' `
                        -ResourceDisplayName (ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'DisplayName')) `
                        -ResourceIdentity $resourceIdentity `
                        -ResourceType (ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'RecipientTypeDetails')) `
                        -AccessRights 'FullAccess' `
                        -Source 'Get-EXOMailboxPermission'))
                    $fullAccessMatchCount++
                }
            }
            catch {
                if (Test-PermissionQueryNoResultsError -ErrorRecord $_) {
                    continue
                }
                $reason = "Full Access scan failed for {0}: {1}" -f $resourceIdentity, (Get-ExceptionText -ErrorRecord $_)
                Write-Warning $reason
                [void]$script:ReverseDelegationPartialReasons.Add($reason)
            }
        }
        Write-Progress -Activity 'Scanning Full Access assignments' -Completed
        Write-Host ("Full Access scan completed. Found {0:N0} direct assignment(s)." -f $fullAccessMatchCount) -ForegroundColor Green
    }
    else {
        $reason = 'Full Access scan was skipped by the administrator.'
        Write-Warning $reason
        [void]$script:ReverseDelegationPartialReasons.Add($reason)
    }

    Write-Host 'Loading tenant-wide Send As permissions for local matching...' -ForegroundColor Cyan
    try {
        if (Get-Command Get-EXORecipientPermission -ErrorAction SilentlyContinue) {
            $sendAsSource = 'Get-EXORecipientPermission'
            $allSendAsEntries = @(Invoke-ReadWithRetry -Operation 'Read tenant-wide Send As permissions' -ScriptBlock {
                Get-EXORecipientPermission -ResultSize Unlimited -ErrorAction Stop
            })
        }
        else {
            Write-Warning 'Get-EXORecipientPermission is unavailable in this Exchange Online module version. Using the older Get-RecipientPermission cmdlet.'
            $sendAsSource = 'Get-RecipientPermission'
            $allSendAsEntries = @(Invoke-ReadWithRetry -Operation 'Read tenant-wide Send As permissions using compatibility cmdlet' -ScriptBlock {
                Get-RecipientPermission -ResultSize Unlimited -ErrorAction Stop
            })
        }
    }
    catch {
        if (Test-PermissionQueryNoResultsError -ErrorRecord $_) {
            $allSendAsEntries = @()
        }
        else {
            throw
        }
    }
    $sendAsMatchCount = 0
    foreach ($entry in $allSendAsEntries) {
        if (-not (Test-AccessRight -AccessRights (Get-SafeProperty -InputObject $entry -Name 'AccessRights') -RequiredRight 'SendAs')) {
            continue
        }
        if (-not (Test-ReverseDelegationIdentityMatch -Value (Get-SafeProperty -InputObject $entry -Name 'Trustee') -IdentityKeys $IdentityKeys)) {
            continue
        }
        $resourceIdentity = ConvertTo-PlainString (Get-SafeProperty -InputObject $entry -Name 'Identity')
        if ($resourceIdentity -and -not (Test-ReverseDelegationIdentityMatch -Value $resourceIdentity -IdentityKeys $IdentityKeys)) {
            $rows.Add((New-ReverseDelegationRow -AssignmentType 'SendAs' -ResourceIdentity $resourceIdentity -AccessRights 'SendAs' -Source $sendAsSource))
            $sendAsMatchCount++
        }
    }
    Write-Host ("Send As scan completed. Found {0:N0} direct assignment(s)." -f $sendAsMatchCount) -ForegroundColor Green

    Write-Host 'Scanning Send on Behalf assignments...' -ForegroundColor Cyan
    $sendOnBehalfMatchCount = 0
    foreach ($mailbox in $mailboxes) {
        if (-not (Test-ReverseDelegationIdentityMatch -Value (Get-SafeProperty -InputObject $mailbox -Name 'GrantSendOnBehalfTo') -IdentityKeys $IdentityKeys)) {
            continue
        }
        $rows.Add((New-ReverseDelegationRow `
            -AssignmentType 'SendOnBehalf' `
            -ResourceDisplayName (ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'DisplayName')) `
            -ResourceIdentity (ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'PrimarySmtpAddress')) `
            -ResourceType (ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'RecipientTypeDetails')) `
            -AccessRights 'SendOnBehalf' `
            -Source 'Get-EXOMailbox'))
        $sendOnBehalfMatchCount++
    }
    Write-Host ("Send on Behalf scan completed. Found {0:N0} direct assignment(s)." -f $sendOnBehalfMatchCount) -ForegroundColor Green

    return @($rows.ToArray())
}
function Get-ReverseDelegationGroupAssignments {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][hashtable]$IdentityKeys
    )

    $rows = New-Object System.Collections.Generic.List[object]
    Write-Host 'Scanning Exchange group ownership...' -ForegroundColor Cyan
    $groups = @(Invoke-ReadWithRetry -Operation 'Read Exchange groups for reverse ownership' -ScriptBlock {
        Get-DistributionGroup -ManagedBy $Target.Identity -ResultSize Unlimited -ErrorAction Stop
    })
    foreach ($group in $groups) {
        $rows.Add((New-ReverseDelegationRow `
            -AssignmentType 'GroupOwner' `
            -ResourceDisplayName (ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'DisplayName')) `
            -ResourceIdentity (ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'PrimarySmtpAddress')) `
            -ResourceType (ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'RecipientTypeDetails')) `
            -AccessRights 'Owner' `
            -Source 'Get-DistributionGroup'))
    }

    $mailbox = Invoke-ReadWithRetry -Operation 'Read user distinguished name for reverse membership' -ScriptBlock {
        Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
    }
    $distinguishedName = ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'DistinguishedName')
    if ($distinguishedName) {
        Write-Host 'Scanning direct Exchange group membership...' -ForegroundColor Cyan
        $dnLiteral = Escape-ExchangeFilterLiteral -Value $distinguishedName
        try {
            $memberGroups = @(Invoke-ReadWithRetry -Operation 'Search direct Exchange group membership' -ScriptBlock {
                Get-DistributionGroup -Filter "Members -eq '$dnLiteral'" -ResultSize Unlimited -ErrorAction Stop
            })
            foreach ($group in $memberGroups) {
                $rows.Add((New-ReverseDelegationRow `
                    -AssignmentType 'DirectGroupMember' `
                    -ResourceDisplayName (ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'DisplayName')) `
                    -ResourceIdentity (ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'PrimarySmtpAddress')) `
                    -ResourceType (ConvertTo-PlainString (Get-SafeProperty -InputObject $group -Name 'RecipientTypeDetails')) `
                    -AccessRights 'Member' `
                    -Source 'Get-DistributionGroup'))
            }
        }
        catch {
            $reason = "Direct group membership could not be searched with the tenant's Exchange filter implementation: {0}" -f (Get-ExceptionText -ErrorRecord $_)
            Write-Warning $reason
            [void]$script:ReverseDelegationPartialReasons.Add($reason)
        }
    }

    return @($rows.ToArray())
}
function Get-ReverseDelegationCalendarAssignments {
    param([Parameter(Mandatory = $true)]$Target)

    $rows = New-Object System.Collections.Generic.List[object]
    $mailboxes = @(Get-ExchangeRecipientDirectory | Where-Object {
        (ConvertTo-PlainString (Get-SafeProperty -InputObject $_ -Name 'RecipientTypeDetails')) -in @('UserMailbox', 'SharedMailbox')
    })
    Write-Host ''
    Write-Warning ("A complete primary-calendar scan requires up to two Exchange reads for each of {0:N0} mailboxes and can take a long time." -f $mailboxes.Count)

    for ($index = 0; $index -lt $mailboxes.Count; $index++) {
        $mailbox = $mailboxes[$index]
        $mailboxIdentity = ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'PrimarySmtpAddress')
        if (-not $mailboxIdentity -or $mailboxIdentity -ieq $Target.Identity) { continue }
        $percent = if ($mailboxes.Count -gt 0) { [int](($index + 1) * 100 / $mailboxes.Count) } else { 100 }
        Write-Progress -Activity 'Scanning primary calendar permissions' -Status ("{0} of {1}: {2}" -f ($index + 1), $mailboxes.Count, $mailboxIdentity) -PercentComplete $percent
        try {
            $calendar = Get-PrimaryCalendarFolder -Target ([pscustomobject]@{
                Identity = $mailboxIdentity
                PrimarySmtpAddress = $mailboxIdentity
            })
            $entries = @(Get-MailboxFolderPermission -Identity $calendar.Identity -User $Target.Identity -ErrorAction Stop)
            foreach ($entry in $entries) {
                $userText = Get-CalendarPermissionPrincipalIdentity -PermissionEntry $entry
                if ($userText -in @('Default', 'Anonymous')) { continue }
                $rows.Add((New-ReverseDelegationRow `
                    -AssignmentType 'PrimaryCalendar' `
                    -ResourceDisplayName (ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'DisplayName')) `
                    -ResourceIdentity $mailboxIdentity `
                    -ResourceType (ConvertTo-PlainString (Get-SafeProperty -InputObject $mailbox -Name 'RecipientTypeDetails')) `
                    -AccessRights (ConvertTo-StringList (Get-SafeProperty -InputObject $entry -Name 'AccessRights')) `
                    -SharingPermissionFlags (ConvertTo-StringList (Get-SafeProperty -InputObject $entry -Name 'SharingPermissionFlags')) `
                    -Source 'Get-MailboxFolderPermission'))
            }
        }
        catch {
            if ((Test-CalendarPermissionEntryNotFoundError -ErrorRecord $_) -or (Test-NotFoundError -ErrorRecord $_)) {
                continue
            }
            $reason = "Calendar scan failed for {0}: {1}" -f $mailboxIdentity, (Get-ExceptionText -ErrorRecord $_)
            Write-Warning $reason
            [void]$script:ReverseDelegationPartialReasons.Add($reason)
        }
    }
    Write-Progress -Activity 'Scanning primary calendar permissions' -Completed
    return @($rows.ToArray())
}
function Export-ReverseDelegationAssignments {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Rows,
        [bool]$IncludeFullAccess = $false,
        [bool]$IncludeCalendars = $false
    )

    Initialize-OutputDirectories
    $safeName = ConvertTo-SafeFileName -Value $Target.Identity
    $path = Get-UniqueMessageTraceExportPath -BaseName ("ReverseDelegation-$safeName")
    $reasons = @($script:ReverseDelegationPartialReasons | ForEach-Object { Protect-EvidenceError $_ })
    if (-not $IncludeFullAccess) { $reasons += 'Full Access scan skipped.' }
    if (-not $IncludeCalendars) { $reasons += 'Calendar scan skipped.' }
    $exportRows = @($Rows | Where-Object { $null -ne $_ } | ForEach-Object {
        [pscustomobject][ordered]@{
            DelegateDisplayName    = $Target.DisplayName
            DelegateIdentity       = $Target.Identity
            DelegateObjectId       = $Target.ObjectId
            AssignmentType         = $_.AssignmentType
            ResourceDisplayName    = $_.ResourceDisplayName
            ResourceIdentity       = $_.ResourceIdentity
            ResourceType           = $_.ResourceType
            AccessRights           = $_.AccessRights
            SharingPermissionFlags = $_.SharingPermissionFlags
            Source                 = $_.Source
            SearchComplete         = ($reasons.Count -eq 0)
            PartialWarningCount    = $reasons.Count
            ExportedAtLocal        = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
            ExportedAtUtc          = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
            FullAccessIncluded     = $IncludeFullAccess
            CalendarsIncluded      = $IncludeCalendars
            PartialReasons         = $reasons -join '; '
        }
    })
    if ($exportRows.Count -eq 0) {
        $exportRows = @([pscustomobject][ordered]@{
            DelegateDisplayName = $Target.DisplayName; DelegateIdentity = $Target.Identity; DelegateObjectId = $Target.ObjectId
            AssignmentType = ''; ResourceDisplayName = ''; ResourceIdentity = ''; ResourceType = ''; AccessRights = ''
            SharingPermissionFlags = ''; Source = ''; SearchComplete = ($reasons.Count -eq 0)
            PartialWarningCount = $reasons.Count; ExportedAtLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
            ExportedAtUtc = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
            FullAccessIncluded = $IncludeFullAccess; CalendarsIncluded = $IncludeCalendars; PartialReasons = $reasons -join '; '
        })
    }
    $exportRows | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    Write-AuditRecord -Action 'ExportReverseDelegation' -Target $Target -Result $(if ($reasons.Count) { 'Partial' } else { 'Success' }) -Verified ($reasons.Count -eq 0) -Details ("RowCount={0}; FullAccessScan={1}; CalendarScan={2}" -f $Rows.Count, $IncludeFullAccess, $IncludeCalendars)
    Write-Host ("Reverse-delegation export created: {0}" -f $path) -ForegroundColor Green
}
function Invoke-ReverseDelegationSearch {
    param([Parameter(Mandatory = $true)]$Target)

    Write-Host ''
    Write-Host ("Reverse Exchange access search for {0} <{1}>" -f $Target.DisplayName, $Target.Identity) -ForegroundColor Cyan
    Write-Host 'This reports direct Exchange assignments. Nested group membership is not expanded.' -ForegroundColor Gray
    $script:ReverseDelegationPartialReasons = New-Object System.Collections.ArrayList
    Write-Warning 'Exchange does not provide a tenant-wide Full Access query. A complete check requires one permission read for every Exchange mailbox and can take a very long time in a large tenant.'
    $includeFullAccess = Confirm-Action -Prompt 'Include the very slow tenant-wide Full Access scan?' -Default No
    $includeCalendars = Confirm-Action -Prompt 'Include a tenant-wide primary-calendar permission scan?' -Default No
    $identityKeys = Get-ReverseDelegationIdentityKeys -Target $Target
    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($row in @(Get-ReverseDelegationMailboxAssignments -Target $Target -IdentityKeys $identityKeys -IncludeFullAccess $includeFullAccess)) { $rows.Add($row) }
    foreach ($row in @(Get-ReverseDelegationGroupAssignments -Target $Target -IdentityKeys $identityKeys)) { $rows.Add($row) }
    if ($includeCalendars) {
        foreach ($row in @(Get-ReverseDelegationCalendarAssignments -Target $Target)) { $rows.Add($row) }
    }

    $uniqueRows = @($rows.ToArray() | Sort-Object AssignmentType, ResourceIdentity, AccessRights -Unique)
    Write-Host ''
    Write-Host 'Reverse Exchange assignments' -ForegroundColor Cyan
    if ($uniqueRows.Count -eq 0) {
        Write-Host 'No direct Exchange assignments were observed in the sections read.' -ForegroundColor Yellow
    }
    else {
        $uniqueRows | Format-Table AssignmentType, ResourceDisplayName, ResourceIdentity, ResourceType, AccessRights -AutoSize | Out-Host
    }
    $partialReasonCount = $script:ReverseDelegationPartialReasons.Count
    if ($partialReasonCount -gt 0) {
        Write-Warning ("The reverse search completed with {0} partial-scan warning(s). Review the warnings and CSV before treating the report as complete." -f $partialReasonCount)
    }
    $complete = $partialReasonCount -eq 0 -and $includeFullAccess -and $includeCalendars
    if (-not $complete) { Write-Warning "Incomplete scope: Full Access included=$includeFullAccess; calendars included=$includeCalendars." }
    $auditResult = if ($complete) { 'Success' } else { 'PartialSuccess' }
    Write-AuditRecord -Action 'SearchReverseDelegation' -Target $Target -Result $auditResult -Verified $complete -Details ("RowCount={0}; FullAccessScan={1}; CalendarScan={2}; PartialWarnings={3}" -f $uniqueRows.Count, $includeFullAccess, $includeCalendars, $partialReasonCount)
    if (Confirm-Action -Prompt 'Export these reverse-delegation results to CSV?' -Default Yes) {
        Export-ReverseDelegationAssignments -Target $Target -Rows $uniqueRows -IncludeFullAccess $includeFullAccess -IncludeCalendars $includeCalendars
    }
}
function Invoke-UserMailboxPermissionsMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        Write-Host 'Mailbox and calendar permissions' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Current access'
        Write-Host '[1] View mailbox and calendar permissions'
        Write-Host '[2] Export mailbox and calendar permissions to CSV'
        Write-Host ''
        Write-Host 'Mailbox delegation'
        Write-Host '[3] Grant mailbox permission'
        Write-Host '[4] Revoke mailbox permission'
        Write-Host ''
        Write-Host 'Primary calendar'
        Write-Host '[5] Add or update calendar permission'
        Write-Host '[6] Remove calendar permission'
        Write-Host ''
        Show-ToolkitNavigationOptions -Service Exchange

        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Show-Assignments -Target $Target }
                '2' { Export-Assignments -Target $Target }
                '3' { Invoke-MailboxPermissionUserChange -Target $Target -Present $true }
                '4' { Invoke-MailboxPermissionUserChange -Target $Target -Present $false }
                '5' { Invoke-CalendarPermissionUserChange -Target $Target -Present $true }
                '6' { Invoke-CalendarPermissionUserChange -Target $Target -Present $false }
                '0' { return }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default { Write-Warning 'Enter a number from 0 through 6.' }
            }
        }
        catch {
            Write-Host ("Operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-UserMailboxMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        Write-Host 'User mailbox administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Recipient information'
        Write-Host '[1] View recipient and mailbox inspector'
        Write-Host '[2] Export recipient and mailbox inspector to CSV'
        Write-Host ''
        Write-Host 'Access management'
        Write-Host '[3] Manage mailbox and calendar permissions'
        Write-Host '[4] Find this user''s Exchange access'
        Write-Host '[6] Investigate delivered-but-missing mail'
        Write-Host ''
        Write-Host '[5] Select another Exchange recipient'
        Show-ToolkitNavigationOptions -Service Exchange

        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Show-RecipientInspector -Target $Target | Out-Null }
                '2' { Export-RecipientInspector -Target $Target }
                '3' { Invoke-UserMailboxPermissionsMenu -Target $Target }
                '4' { Invoke-ReverseDelegationSearch -Target $Target }
                '5' { return 'Back' }
                '6' { Invoke-ExchangeMailboxInvestigation -Target $Target }
                '0' { return 'Back' }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default { Write-Warning 'Enter a number from 0 through 6.' }
            }
        }
        catch {
            Write-Host ("Operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-GroupMemberChange {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$Present
    )

    $memberIdentity = Read-Host 'User or mail-enabled group name, alias, email address, UPN, or object ID'
    if ([string]::IsNullOrWhiteSpace($memberIdentity)) { return }
    $subject = Resolve-ExchangeGroupMember -Identity $memberIdentity.Trim()
    if (-not $subject) { return }

    $isNestedGroup = Test-StaticMailEnabledGroupType -RecipientType $subject.Type
    $memberKind = if ($isNestedGroup) { 'group' } else { 'user' }
    Write-Host ("Resolved member: {0} <{1}>" -f $subject.DisplayName, $subject.Identity) -ForegroundColor Cyan
    Write-Host ("Member type: {0}" -f $subject.Type) -ForegroundColor Cyan

    if ($Present -and $Target.Type -eq 'MailUniversalSecurityGroup' -and $subject.Type -eq 'MailUniversalDistributionGroup') {
        Write-Warning 'A distribution group is not a security principal. Its recipients can receive group email, but they do not inherit permissions assigned to the mail-enabled security group.'
    }

    $verb = if ($Present) { 'add' } else { 'remove' }
    $direction = if ($Present) { 'to' } else { 'from' }
    $confirmationDefault = if ($Present) { 'Yes' } else { 'No' }
    if (-not (Confirm-Action -Prompt ("Confirm {0} {1} {2} {3} {4}?" -f $verb, $memberKind, $subject.Identity, $direction, $Target.Identity) -Default $confirmationDefault)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return
    }

    Set-ExchangeGroupMemberSafe -Target $Target -Subject $subject -Present $Present | Out-Null
}
function Invoke-ExchangeGroupOwnerChange {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$Present
    )

    $userIdentity = Read-Host 'Owner name, alias, email address, UPN, or object ID'
    if ([string]::IsNullOrWhiteSpace($userIdentity)) { return }

    $subject = Resolve-ExchangeUser -Identity $userIdentity.Trim()
    if (-not $subject) { return }
    Write-Host ("Resolved owner: {0} <{1}>" -f $subject.DisplayName, $subject.Identity) -ForegroundColor Cyan

    $verb = if ($Present) { 'add' } else { 'remove' }
    $direction = if ($Present) { 'to' } else { 'from' }
    $confirmationDefault = if ($Present) { 'Yes' } else { 'No' }
    if (-not (Confirm-Action -Prompt ("Confirm {0} {1} as an owner {2} {3}?" -f $verb, $subject.Identity, $direction, $Target.Identity) -Default $confirmationDefault)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return
    }

    Set-ExchangeGroupOwnerSafe -Target $Target -Subject $subject -Present $Present | Out-Null
}
function Get-ExchangeGroupSenderAccessState {
    param([Parameter(Mandatory = $true)]$Target)

    if ($Target.Type -notin @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup')) {
        throw 'Sender-access controls are available only for distribution groups and mail-enabled security groups.'
    }

    $group = Invoke-ReadWithRetry -Operation 'Read Exchange group sender-access setting' -ScriptBlock {
        Get-DistributionGroup -Identity $Target.Identity -ErrorAction Stop
    }
    $requireAuthentication = Test-BooleanTrue (Get-SafeProperty -InputObject $group -Name 'RequireSenderAuthenticationEnabled' -DefaultValue $true)
    return [pscustomobject]@{
        RequireAuthentication = $requireAuthentication
        AllowExternalSenders  = -not $requireAuthentication
        StateText             = if ($requireAuthentication) { 'Internal senders only' } else { 'Internal and external senders' }
    }
}
function Test-ExchangeGroupSenderAccessState {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$AllowExternalSenders
    )

    $state = Get-ExchangeGroupSenderAccessState -Target $Target
    return ($state.AllowExternalSenders -eq $AllowExternalSenders)
}
function Set-ExchangeGroupSenderAccessSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][bool]$AllowExternalSenders
    )

    $correlationId = [guid]::NewGuid().ToString()
    $previous = Get-ExchangeGroupSenderAccessState -Target $Target
    $previousState = $previous.StateText
    $requestedState = if ($AllowExternalSenders) { 'Internal and external senders' } else { 'Internal senders only' }
    $requireAuthentication = -not $AllowExternalSenders

    if ($previous.AllowExternalSenders -eq $AllowExternalSenders) {
        Write-Host ("No change required: sender access is already set to '{0}'." -f $requestedState) -ForegroundColor Yellow
        Write-AuditRecord -Action 'SetGroupSenderAccess' -Target $Target -Permission 'SenderAccess' -PreviousState $previousState -RequestedState $requestedState -Result 'NoChange' -Verified $true -CorrelationId $correlationId
        return
    }

    $lastError = $null
    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        if ($attempt -gt 1) {
            try {
                if (Test-ExchangeGroupSenderAccessState -Target $Target -AllowExternalSenders $AllowExternalSenders) {
                    Write-Host 'The requested sender-access setting was confirmed before retrying; no duplicate write was sent.' -ForegroundColor Green
                    Write-AuditRecord -Action 'SetGroupSenderAccess' -Target $Target -Permission 'SenderAccess' -PreviousState $previousState -RequestedState $requestedState -Result 'SuccessAfterVerification' -Verified $true -CorrelationId $correlationId
                    return
                }
            }
            catch {
                $message = Get-ExceptionText -ErrorRecord $_
                Write-AuditRecord -Action 'SetGroupSenderAccess' -Target $Target -Permission 'SenderAccess' -PreviousState $previousState -RequestedState $requestedState -Result 'PreRetryCheckFailed' -Verified $false -CorrelationId $correlationId -ErrorMessage $message
                throw
            }
        }

        $writeHadTransientError = $false
        try {
            Set-DistributionGroup -Identity $Target.Identity `
                -RequireSenderAuthenticationEnabled $requireAuthentication `
                -BypassSecurityGroupManagerCheck `
                -ErrorAction Stop
            $lastError = $null
        }
        catch {
            $lastError = $_
            $writeHadTransientError = Test-TransientError -ErrorRecord $_
            if (-not $writeHadTransientError) {
                Start-Sleep -Seconds 2
                try {
                    if (Test-ExchangeGroupSenderAccessState -Target $Target -AllowExternalSenders $AllowExternalSenders) {
                        Write-Host 'The write returned an error, but the requested sender-access setting is present and verified.' -ForegroundColor Green
                        Write-AuditRecord -Action 'SetGroupSenderAccess' -Target $Target -Permission 'SenderAccess' -PreviousState $previousState -RequestedState $requestedState -Result 'SuccessAfterVerification' -Verified $true -CorrelationId $correlationId
                        return
                    }
                }
                catch {
                    # Preserve the original write error as the primary failure.
                }

                $message = Get-ExceptionText -ErrorRecord $lastError
                Write-AuditRecord -Action 'SetGroupSenderAccess' -Target $Target -Permission 'SenderAccess' -PreviousState $previousState -RequestedState $requestedState -Result 'Failed' -Verified $false -CorrelationId $correlationId -ErrorMessage $message
                throw $lastError
            }
        }

        foreach ($delay in @(2, 4, 8)) {
            Start-Sleep -Seconds $delay
            try {
                if (Test-ExchangeGroupSenderAccessState -Target $Target -AllowExternalSenders $AllowExternalSenders) {
                    $result = if ($lastError) { 'SuccessAfterVerification' } else { 'Success' }
                    Write-Host ("Group sender access was updated and verified: {0}." -f $requestedState) -ForegroundColor Green
                    Write-AuditRecord -Action 'SetGroupSenderAccess' -Target $Target -Permission 'SenderAccess' -PreviousState $previousState -RequestedState $requestedState -Result $result -Verified $true -CorrelationId $correlationId
                    return
                }
            }
            catch {
                $lastError = $_
            }
        }

        if ($attempt -lt $script:WriteAttemptCount) {
            $reason = if ($writeHadTransientError) { 'a transient service error' } else { 'the state could not yet be verified' }
            Write-Warning ("Retrying the sender-access change safely after {0}; current state will be checked before another write." -f $reason)
        }
    }

    $message = if ($lastError) { Get-ExceptionText -ErrorRecord $lastError } else { 'The requested sender-access setting could not be verified.' }
    Write-AuditRecord -Action 'SetGroupSenderAccess' -Target $Target -Permission 'SenderAccess' -PreviousState $previousState -RequestedState $requestedState -Result 'FailedVerification' -Verified $false -CorrelationId $correlationId -ErrorMessage $message
    throw $message
}
function Invoke-ExchangeGroupSenderAccessMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        $state = Get-ExchangeGroupSenderAccessState -Target $Target
        Write-Host 'Exchange group sender access' -ForegroundColor Cyan
        Write-Host ("Current setting  : {0}" -f $state.StateText)
        Write-Host ("External senders : {0}" -f $(if ($state.AllowExternalSenders) { 'Allowed' } else { 'Blocked' }))
        Write-Host ''
        Write-Host '[1] Internal senders only'
        Write-Host '[2] Allow internal and external senders'
        Show-ToolkitNavigationOptions -Service Exchange

        $selection = (Read-Host 'Selection').Trim()
        $selectionIsValid = $true
        switch ($selection) {
            '1' { $allowExternalSenders = $false }
            '2' { $allowExternalSenders = $true }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
            default {
                Write-Warning 'Enter 0, 1, or 2.'
                $selectionIsValid = $false
            }
        }
        if (-not $selectionIsValid) { continue }

        if ($state.AllowExternalSenders -eq $allowExternalSenders) {
            Set-ExchangeGroupSenderAccessSafe -Target $Target -AllowExternalSenders $allowExternalSenders
            continue
        }

        if ($allowExternalSenders) {
            $prompt = "Allow internal and unauthenticated external senders to email $($Target.Identity)?"
            $confirmationDefault = 'No'
        }
        else {
            $prompt = "Restrict $($Target.Identity) to authenticated internal senders only?"
            $confirmationDefault = 'Yes'
        }

        if (-not (Confirm-Action -Prompt $prompt -Default $confirmationDefault)) {
            Write-Host 'Cancelled.' -ForegroundColor Yellow
            continue
        }

        Set-ExchangeGroupSenderAccessSafe -Target $Target -AllowExternalSenders $allowExternalSenders
    }
}
function Get-ExchangeGroupNodeMembers {
    param(
        [Parameter(Mandatory = $true)][string]$Type,
        [Parameter(Mandatory = $true)][string]$Identity,
        [ValidateSet('Preview','Stored')][string]$DynamicSource = 'Preview',
        [switch]$SkipUnifiedMemberCounts
    )

    $result = [pscustomobject]@{
        Members         = @()
        ExpansionMethod = 'None'
        MemberCount     = $null
        Status          = 'Success'
        Message         = ''
    }

    try {
        switch ($Type) {
            { $_ -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup', 'MailNonUniversalGroup', 'RoomList') } {
                $result.ExpansionMethod = 'StaticMembership'
                $result.Members = @(Invoke-ReadWithRetry -Operation "Read members of $Identity" -ScriptBlock {
                    @(Get-DistributionGroupMember -Identity $Identity -ResultSize Unlimited -ErrorAction Stop)
                })
            }
            'DynamicDistributionGroup' {
                if ($DynamicSource -eq 'Stored') {
                    $result.ExpansionMethod = 'DynamicStored'
                    if (-not (Get-Command Get-DynamicDistributionGroupMember -ErrorAction SilentlyContinue)) {
                        throw 'Get-DynamicDistributionGroupMember is unavailable in this session. Stored delivery membership was not read.'
                    }
                    $result.Message = 'Current stored DDG membership; not historical delivery evidence.'
                    $result.Members = @(Invoke-ReadWithRetry -Operation "Read stored dynamic group membership for $Identity" -ScriptBlock {
                        Get-DynamicDistributionGroupMember -Identity $Identity -ResultSize Unlimited -ErrorAction Stop
                    })
                    break
                }
                $result.ExpansionMethod = 'DynamicPreview'
                $groups = @(Invoke-ReadWithRetry -Operation "Read dynamic group $Identity" -ScriptBlock {
                    @(Get-DynamicDistributionGroup -Identity $Identity -ErrorAction Stop)
                })
                if ($groups.Count -ne 1) {
                    throw 'The dynamic group identity did not resolve to exactly one group.'
                }
                $ddg = $groups[0]
                $filter = (ConvertTo-PlainString (Get-SafeProperty $ddg 'RecipientFilter')).Trim()
                if (-not $filter) {
                    throw 'The dynamic group did not return a recipient filter; no preview was run.'
                }

                # RecipientContainer is the documented DDG recipient scope.
                # Do not bind the OU parameter to a missing or empty value.
                $ou = (ConvertTo-PlainString (Get-SafeProperty $ddg 'RecipientContainer')).Trim()
                if (-not $ou) {
                    $ou = (ConvertTo-PlainString (Get-SafeProperty $ddg 'OrganizationalUnit')).Trim()
                }
                $previewParameters = @{
                    RecipientPreviewFilter = $filter
                    ResultSize            = 'Unlimited'
                    ErrorAction           = 'Stop'
                }
                $result.Message = 'Point-in-time filter preview; not the stored delivery membership.'
                if ($ou) {
                    $previewParameters['OrganizationalUnit'] = $ou
                }
                else {
                    $result.Message += ' No recipient container or OU was returned; no OU scope was applied.'
                }
                $result.Members = @(Invoke-ReadWithRetry -Operation "Preview dynamic group $Identity" -ScriptBlock {
                    @(Get-Recipient @previewParameters)
                })
            }
            'GroupMailbox' {
                if ($SkipUnifiedMemberCounts) {
                    $result.Message = 'A group mailbox is one delivery target. Member and subscriber links are independent.'
                    return $result
                }
                $result.ExpansionMethod = 'UnifiedGroupLinks'
                $result.Members = @(Invoke-ReadWithRetry -Operation "Read Microsoft 365 Group member links for $Identity" -ScriptBlock {
                    @(Get-UnifiedGroupLinks -Identity $Identity -LinkType Members -ResultSize Unlimited -ErrorAction Stop)
                })
            }
            default {
                $result.Status = 'Unsupported'
                $result.Message = "Group type '$Type' is not supported for expansion."
                return $result
            }
        }
        $result.Members = @($result.Members | Where-Object { $null -ne $_ })
        $result.MemberCount = $result.Members.Count
    }
    catch {
        $result.Status = 'Error'
        $result.Message = Get-ExceptionText -ErrorRecord $_
    }
    return $result
}
function Get-ExchangeEffectiveGroupMembers {
    param(
        [Parameter(Mandatory = $true)]$RootGroup,
        [switch]$IncludeReaders,
        [switch]$SkipUnifiedMemberCounts,
        [ValidateSet('Preview','Stored')][string]$DynamicSource = 'Preview',
        [hashtable]$ReadCache = @{},
        $SelectedRecipient,
        [string]$SelectedSmtp
    )

    $timer = [System.Diagnostics.Stopwatch]::StartNew()
    $queue = New-Object System.Collections.Queue
    $queue.Enqueue([pscustomobject]@{ Recipient = $RootGroup; Parent = $null; ReaderOnly = $false; Key = ''; Path = ''; Depth = 0 })
    $members = New-Object System.Collections.Generic.List[object]
    $memberKeys = New-Object System.Collections.Generic.List[object]
    $memberParents = New-Object System.Collections.Generic.List[object]
    $memberExternalAddresses = New-Object System.Collections.Generic.List[string]
    $selectedPaths = New-Object System.Collections.Generic.List[object]
    $logRows = New-Object System.Collections.Generic.List[object]
    $unifiedGroups = @{}
    $selectedId = ConvertTo-PlainString (Get-SafeProperty $SelectedRecipient 'ExternalDirectoryObjectId')
    $selectedNative = ConvertTo-PlainString (Get-SafeProperty $SelectedRecipient 'Identity')
    $selectedProjections = @($SelectedSmtp, (ConvertTo-PlainString (Get-SafeProperty $SelectedRecipient 'PrimarySmtpAddress')))
    $selectedProjections += @(Get-SafeProperty $SelectedRecipient 'EmailAddresses' | Where-Object { "$_" -match '^(?i)smtp:' } | ForEach-Object { "$_".Substring(5) })
    $stats = [pscustomobject]@{
        UniqueRecipients = 0
        ExternalCount    = 0
        ReaderCount      = 0
        GroupsTraversed  = 0
        MaxDepth         = 0
        DuplicatePaths   = 0
        CyclesSkipped    = 0
        UnsupportedNodes = 0
        ErrorNodes       = 0
        Duration         = [timespan]::Zero
        Truncated        = $false
    }
    # Reader-only rows are output, not traversal. They must not consume the
    # delivery-node budget and starve groups that still need expansion.
    $deliveryVisited = 0
    $deliveryQueued = 1
    $rootName = ''
    $rootIdentity = ''

    while ($queue.Count -gt 0) {
        $node = $queue.Dequeue()
        if (-not $node.ReaderOnly) {
            $deliveryVisited++
            $deliveryQueued--
        }
        $recipient = $node.Recipient
        $type = ConvertTo-PlainString (Get-SafeProperty $recipient 'RecipientTypeDetails')
        $baseType = ConvertTo-PlainString (Get-SafeProperty $recipient 'RecipientType')
        if (-not $type) { $type = $baseType }
        $smtpAddress = (ConvertTo-PlainString (Get-SafeProperty $recipient 'PrimarySmtpAddress')).Trim()
        $objectId = (ConvertTo-PlainString (Get-SafeProperty $recipient 'ExternalDirectoryObjectId')).Trim()
        $identity = $smtpAddress
        if (-not $identity) {
            $identity = (ConvertTo-PlainString (Get-SafeProperty $recipient 'Identity')).Trim()
            if (-not $identity) { $identity = $objectId }
        }
        if ($identity) {
            # SMTP is shared across the Exchange endpoints even when only one
            # returns ExternalDirectoryObjectId for the same recipient.
            $node.Key = Get-ExchangeRecipientTraversalKey -Recipient ([pscustomobject]@{
                Identity = $identity
                ObjectId = $(if (-not $smtpAddress) { $objectId })
            })
        }
        $displayName = ConvertTo-PlainString (Get-SafeProperty $recipient 'DisplayName')
        if (-not $displayName) { $displayName = $identity }
        $nativeIdentity = (ConvertTo-PlainString (Get-SafeProperty $recipient 'Identity')).Trim()
        $label = if ($identity) { $identity } elseif ($displayName) { $displayName } else { '(unknown recipient)' }
        if ($null -eq $node.Parent) {
            $rootName = $displayName
            $rootIdentity = $identity
            $node.Path = $label
        }
        elseif ($node.ReaderOnly) {
            $node.Path = $node.Parent.Path
            $node.Depth = $node.Parent.Depth
        }
        else {
            $node.Path = '{0} > {1}' -f $node.Parent.Path, $label
            $node.Depth = $node.Parent.Depth + 1
        }
        $stats.MaxDepth = [Math]::Max($stats.MaxDepth, $node.Depth)

        $isUnified = $type -eq 'GroupMailbox' -and -not $node.ReaderOnly
        $groupTypes = @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup', 'MailNonUniversalGroup', 'RoomList', 'DynamicDistributionGroup', 'GroupMailbox')
        $isGroup = -not $node.ReaderOnly -and ($type -in $groupTypes -or $baseType -in $groupTypes)
        $delivery = if ($node.ReaderOnly) { 'ReaderOnly' } elseif ($isUnified) { 'GroupMailbox' } else { 'Recipient' }
        $externalAddress = (ConvertTo-PlainString (Get-SafeProperty $recipient 'ExternalEmailAddress')).Trim()
        # Hybrid Remote* mailboxes are on-premises mailboxes in the same organization.
        # They can expose a routing address in ExternalEmailAddress, so force them internal.
        $isExternal = $false
        if ($type -notlike 'Remote*') {
            $isExternal = [bool]$externalAddress -or $type -in @('MailContact', 'MailUser', 'GuestMailUser')
        }
        $logRow = [pscustomobject][ordered]@{
            Group           = $displayName
            Identity        = $identity
            Depth           = $node.Depth
            Path            = $node.Path
            Type            = $type
            ExpansionMethod = 'None'
            MemberCount     = $null
            CycleSkipped    = $false
            Status          = 'Success'
            Message         = ''
        }
        if (-not $node.Key -or -not $type -or (-not $isGroup -and -not $node.ReaderOnly -and -not $smtpAddress -and -not $isExternal -and $type -notlike 'Remote*')) {
            $stats.UnsupportedNodes++
            $logRow.Status = 'Unsupported'
            $logRow.Message = 'The node has no usable identity, recipient type, or delivery address.'
            $logRows.Add($logRow)
            continue
        }

        if ($isGroup) {
            # A repeated ancestor is a cycle; a shared group reached through
            # another branch is a valid path and must still be followed.
            $ancestor = $node.Parent
            while ($null -ne $ancestor -and $ancestor.Key -ne $node.Key) { $ancestor = $ancestor.Parent }
            if ($null -ne $ancestor) {
                $stats.CyclesSkipped++
                $logRow.CycleSkipped = $true
                $logRow.Status = 'Skipped'
                $logRow.Message = 'The group already appears in this path.'
                $logRows.Add($logRow)
                continue
            }

            $sourceKey = if ($type -eq 'DynamicDistributionGroup') { $DynamicSource }
                elseif ($isUnified -and $SkipUnifiedMemberCounts) { 'NoLinkRead' }
                else { 'Current' }
            $readKey = "$type|$sourceKey|$($node.Key)"
            if (-not $isUnified -and (($deliveryVisited + $deliveryQueued) -ge $script:NestedGroupTraversalLimit)) {
                $cachedExpansion = $ReadCache[$readKey]
                if ($null -eq $cachedExpansion -or $cachedExpansion.Members.Count -gt 0) {
                    $stats.Truncated = $true
                    $logRow.Status = 'Truncated'
                    $logRow.Message = 'Expansion skipped because the traversal limit was reached before this group was processed.'
                    $logRows.Add($logRow)
                    continue
                }
            }
            $stats.GroupsTraversed++
            # Keep live reads only for this report. Replay the same results
            # for additional paths, including a single preview per DDG.
            if (-not $ReadCache.ContainsKey($readKey)) {
                $ReadCache[$readKey] = Get-ExchangeGroupNodeMembers -Type $type -Identity $identity -DynamicSource $DynamicSource -SkipUnifiedMemberCounts:$SkipUnifiedMemberCounts
            }
            $expansion = $ReadCache[$readKey]
            if ($isUnified) { $unifiedGroups[$identity] = $recipient }
            $logRow.ExpansionMethod = $expansion.ExpansionMethod
            $logRow.MemberCount = $expansion.MemberCount
            $logRow.Status = $expansion.Status
            $logRow.Message = $expansion.Message
            $logRows.Add($logRow)
            if ($expansion.Status -eq 'Unsupported') { $stats.UnsupportedNodes++ }
            if ($expansion.Status -eq 'Error') { $stats.ErrorNodes++ }

            if (-not $isUnified -or $IncludeReaders) {
                foreach ($child in $expansion.Members) {
                    if ($isUnified) {
                        $queue.Enqueue([pscustomobject]@{ Recipient = $child; Parent = $node; ReaderOnly = $true; Key = ''; Path = ''; Depth = 0 })
                        continue
                    }
                    if (($deliveryVisited + $deliveryQueued) -ge $script:NestedGroupTraversalLimit) {
                        $stats.Truncated = $true
                        break
                    }
                    $queue.Enqueue([pscustomobject]@{ Recipient = $child; Parent = $node; ReaderOnly = $false; Key = ''; Path = ''; Depth = 0 })
                    $deliveryQueued++
                }
            }
            if (-not $isUnified) { continue }
        }

        # Reader-only access is a separate reporting class. It must not mask
        # a genuine delivery path for a member who is also on a distribution list.
        # Keys are consolidated after traversal so rows that only reveal a shared
        # identifier later can still be merged into one recipient.
        $entryKeys = New-Object System.Collections.Generic.List[string]
        if ($objectId) { $entryKeys.Add((('{0}|id|{1}' -f $delivery, $objectId)).ToLowerInvariant()) }
        if ($smtpAddress) { $entryKeys.Add((('{0}|smtp|{1}' -f $delivery, $smtpAddress)).ToLowerInvariant()) }
        # The native Exchange Identity survives projections that replace the
        # primary SMTP address; fall back to the computed identity when absent.
        $identityKeyValue = if ($nativeIdentity) { $nativeIdentity } else { $identity }
        if ($identityKeyValue) { $entryKeys.Add((('{0}|identity|{1}' -f $delivery, $identityKeyValue)).ToLowerInvariant()) }

        $row = [pscustomobject][ordered]@{
            RootGroup          = $rootName
            RootIdentity       = $rootIdentity
            Path               = $node.Path
            Depth              = $node.Depth
            DisplayName        = $displayName
            PrimarySmtpAddress = $smtpAddress
            RecipientType      = $type
            Delivery           = $delivery
            IsExternal         = $isExternal
            MemberCount        = $logRow.MemberCount
            PathCount          = 1
            Status             = $logRow.Status
        }
        $members.Add($row)
        $memberKeys.Add($entryKeys.ToArray())
        $memberParents.Add($node.Parent)
        $memberExternalAddresses.Add($(if ($isExternal) { $externalAddress -replace '^(?i:smtp:)', '' } else { '' }))
    }

    $entryCount = $members.Count
    if ($entryCount -gt 0) {
        $parent = New-Object 'int[]' $entryCount
        for ($index = 0; $index -lt $entryCount; $index++) { $parent[$index] = $index }
        $keyOwner = @{}
        for ($index = 0; $index -lt $entryCount; $index++) {
            foreach ($key in $memberKeys[$index]) {
                if ($keyOwner.ContainsKey($key)) {
                    $left = $index
                    while ($parent[$left] -ne $left) { $left = $parent[$left] }
                    $right = [int]$keyOwner[$key]
                    while ($parent[$right] -ne $right) { $right = $parent[$right] }
                    if ($left -ne $right) { $parent[$right] = $left }
                }
                else {
                    $keyOwner[$key] = $index
                }
            }
        }

        $grouped = @{}
        for ($index = 0; $index -lt $entryCount; $index++) {
            $root = $index
            while ($parent[$root] -ne $root) { $root = $parent[$root] }
            if (-not $grouped.ContainsKey($root)) {
                $grouped[$root] = New-Object System.Collections.Generic.List[int]
            }
            $grouped[$root].Add($index)
        }

        $consolidated = New-Object System.Collections.Generic.List[object]
        foreach ($group in $grouped.Values) {
            $representative = $members[$group[0]]
            if (-not $representative.PrimarySmtpAddress) {
                foreach ($index in $group) {
                    if ($members[$index].PrimarySmtpAddress) {
                        $representative.PrimarySmtpAddress = $members[$index].PrimarySmtpAddress
                        break
                    }
                }
            }
            $isSelected = $false
            foreach ($index in $group) {
                if ($SelectedSmtp -and $memberExternalAddresses[$index] -ieq $SelectedSmtp) { $isSelected = $true }
                foreach ($projection in $memberKeys[$index]) {
                    $triple = $projection -split '\|', 3
                    if (($triple[1] -eq 'id' -and $selectedId -and $triple[2] -eq $selectedId) -or
                        ($triple[1] -eq 'smtp' -and $triple[2] -in $selectedProjections) -or
                        ($triple[1] -eq 'identity' -and $selectedNative -and $triple[2] -eq $selectedNative)) { $isSelected = $true }
                }
            }
            $distinct = @{}
            foreach ($index in $group) {
                # Consolidation already established that the leaves are the same recipient.
                # Keep one occurrence of each ancestor chain, not each endpoint projection.
                $ancestorKey = if ($memberParents[$index]) { $memberParents[$index].Path } else { '' }
                if (-not $distinct.ContainsKey($ancestorKey)) {
                    $distinct[$ancestorKey] = $true
                    if ($isSelected -and $representative.Delivery -ne 'ReaderOnly') {
                        $selectedPaths.Add([pscustomobject][ordered]@{
                            Path = $members[$index].Path; Depth = $members[$index].Depth; Delivery = $representative.Delivery
                        })
                    }
                }
            }
            $representative.PathCount = $distinct.Count
            $consolidated.Add($representative)
        }
        $members = $consolidated
        $stats.DuplicatePaths = $entryCount - $members.Count
        foreach ($row in $members) {
            if ($row.Delivery -eq 'ReaderOnly') { $stats.ReaderCount++ }
            else {
                $stats.UniqueRecipients++
                if ($row.IsExternal) { $stats.ExternalCount++ }
            }
        }
    }

    if ($stats.Truncated) {
        $logRows.Add([pscustomobject][ordered]@{
            Group = $rootName; Identity = $rootIdentity; Depth = 0; Path = $rootIdentity
            Type = ''; ExpansionMethod = 'None'; MemberCount = $null; CycleSkipped = $false
            Status = 'Truncated'; Message = "The $script:NestedGroupTraversalLimit-node traversal limit left paths unprocessed."
        })
    }

    $timer.Stop()
    $stats.Duration = $timer.Elapsed
    return [pscustomobject]@{
        RootGroup    = $rootName
        RootIdentity = $rootIdentity
        Members      = $members.ToArray()
        LogRows      = $logRows.ToArray()
        Stats        = $stats
        SelectedPaths = @($selectedPaths.ToArray() | Sort-Object Depth, Path)
        UnifiedTargets = @($unifiedGroups.Values)
    }
}
function Export-ExchangeEffectiveGroupMembers {
    param([Parameter(Mandatory = $true)]$Result)

    Initialize-OutputDirectories
    $memberPath = Get-UniqueMessageTraceExportPath -BaseName 'EffectiveGroupRecipients'
    $logPath = Join-Path $script:ExportDirectory ([IO.Path]::GetFileName($memberPath).Replace('EffectiveGroupRecipients-', 'EffectiveGroupTraversal-'))

    if ($Result.Members.Count -gt 0) {
        $Result.Members | Export-Csv -LiteralPath $memberPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    }
    else {
        '"RootGroup","RootIdentity","Path","Depth","DisplayName","PrimarySmtpAddress","RecipientType","Delivery","IsExternal","MemberCount","PathCount","Status"' |
            Set-Content -LiteralPath $memberPath -Encoding UTF8 -ErrorAction Stop
    }
    $Result.LogRows | Export-Csv -LiteralPath $logPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop

    return [pscustomobject]@{
        MembersPath = $memberPath
        LogPath     = $logPath
    }
}
function Show-ExchangeEffectiveGroupMembers {
    param([Parameter(Mandatory = $true)]$Result)

    $stats = $Result.Stats
    Write-Host ''
    Write-Host ("Effective group recipients: {0} <{1}>" -f $Result.RootGroup, $Result.RootIdentity) -ForegroundColor Cyan
    Write-Host ("Unique delivery targets: {0:N0} | External: {1:N0} | Reader-only rows: {2:N0}" -f $stats.UniqueRecipients, $stats.ExternalCount, $stats.ReaderCount)
    Write-Host ("Groups traversed (by path): {0:N0} | Max depth: {1:N0} | Duplicate paths: {2:N0} | Cycles skipped: {3:N0}" -f $stats.GroupsTraversed, $stats.MaxDepth, $stats.DuplicatePaths, $stats.CyclesSkipped)
    Write-Host ("Unsupported nodes: {0:N0} | Errors: {1:N0} | Duration: {2:N1} s" -f $stats.UnsupportedNodes, $stats.ErrorNodes, $stats.Duration.TotalSeconds)
    if ($stats.Truncated) {
        Write-Warning ("TRUNCATED: The {0:N0}-node traversal limit left paths unprocessed. Counts are partial." -f $script:NestedGroupTraversalLimit)
    }
    if ($stats.ErrorNodes -or $stats.UnsupportedNodes) {
        Write-Warning 'Some nodes could not be processed. Export the traversal log for details.'
    }
    Write-Host 'Dynamic groups are point-in-time previews. This is not a message-delivery trace.' -ForegroundColor Gray
    if (Confirm-Action -Prompt 'Export the recipients and traversal log to CSV?' -Default No) {
        $paths = Export-ExchangeEffectiveGroupMembers -Result $Result
        Write-Host ("Recipients export created: {0}" -f $paths.MembersPath) -ForegroundColor Green
        Write-Host ("Traversal export created: {0}" -f $paths.LogPath) -ForegroundColor Green
    }
}
function Invoke-ExchangeGroupExpansionMenu {
    param($Target)

    $allowedTypes = @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup', 'MailNonUniversalGroup', 'RoomList', 'DynamicDistributionGroup', 'GroupMailbox')
    if ($Target) {
        $group = $Target.Raw
    }
    else {
        Write-Host ''
        Write-Host 'Effective group recipients' -ForegroundColor Cyan
        Show-CurrentServiceNavigationOptions
        $search = (Read-Host 'Group name, alias, or email address').Trim()
        if (-not $search -or $search -eq '0') { return }
        if ($search -eq '00') { Invoke-CurrentServiceHome }

        $group = Resolve-ExchangeRecipientSearch -SearchText $search -AllowedRecipientTypes $allowedTypes -OperationLabel 'effective group recipients'
        if (-not $group) {
            if ($script:ExchangeSearchCancelled) { return }
            Write-Warning ("No distribution group, mail-enabled security group, dynamic distribution group, or Microsoft 365 Group matched '{0}'." -f $search)
            return
        }
    }

    $type = ConvertTo-PlainString (Get-SafeProperty $group 'RecipientTypeDetails')
    if ($type -notin $allowedTypes) {
        Write-Warning ("Recipient type '{0}' is not a supported group for effective group recipients." -f $type)
        return
    }

    $includeReaders = Confirm-Action -Prompt 'Expand Microsoft 365 Group members as reader-only rows?' -Default No
    Write-Host 'Reading live group membership...' -ForegroundColor Gray
    $result = Get-ExchangeEffectiveGroupMembers -RootGroup $group -IncludeReaders:$includeReaders
    Show-ExchangeEffectiveGroupMembers -Result $result
}
function New-ExchangeEvidenceSection {
    param([string]$Section, [string]$Source, [ValidateSet('Complete','Partial','Unavailable','Skipped')][string]$Status,
        [AllowEmptyCollection()][object[]]$Items = @(), [string]$Reason = '', [datetime]$ObservedAtUtc = [datetime]::UtcNow)
    return [pscustomobject][ordered]@{
        Section = $Section; Source = $Source; Status = $Status; ObservedAtUtc = $ObservedAtUtc
        Items = @($Items | Where-Object { $null -ne $_ }); Reason = Protect-EvidenceError $Reason
    }
}
function Show-ExchangeEvidence {
    param([object[]]$Sections)
    foreach ($section in $Sections) {
        Write-Host ("{0} | {1} | {2} | {3}" -f $section.Section, $section.Source, $section.Status,
            (Format-MessageTraceLocalTime $section.ObservedAtUtc)) -ForegroundColor Cyan
        if ($section.Reason) { Write-Host $section.Reason -ForegroundColor Yellow }
        if ($section.Items.Count) { $section.Items | Format-List | Out-Host }
        elseif ($section.Status -eq 'Complete') { Write-Host 'No items returned for this scope.' }
    }
}
function Export-ExchangeInvestigation {
    param([ValidateSet('DeliveryCase','GroupDelivery','ResourceInventory')][string]$Kind,
        [string]$Recipient, [object[]]$Sections, [string]$Scope = '')
    $runId = [guid]::NewGuid().ToString()
    $rows = @(foreach ($section in $Sections) {
        $items = if ($section.Items.Count) { $section.Items } else { [pscustomobject]@{} }
        foreach ($item in $items) {
            [pscustomobject][ordered]@{
                RunId = $runId; Scope = $Scope; Recipient = $Recipient
                ObservedAtLocal = Format-MessageTraceLocalTime $section.ObservedAtUtc
                ObservedAtUtc = $section.ObservedAtUtc.ToString('o')
                Section = $section.Section; Source = $section.Source; SectionStatus = $section.Status; Reason = $section.Reason
                MessageTraceId = Get-SafeProperty $item 'MessageTraceId'; MessageId = Get-SafeProperty $item 'MessageId'
                TraceRecipient = Get-SafeProperty $item 'TraceRecipient'; TraceStatus = Get-SafeProperty $item 'TraceStatus'
                LastEvent = Get-SafeProperty $item 'LastEvent'; LastEventUtc = Get-SafeProperty $item 'LastEventUtc'
                Evidence = ConvertTo-Json -InputObject $item -Depth 5 -Compress
            }
        }
    })
    $path = Get-UniqueMessageTraceExportPath -BaseName "Exchange-$Kind"
    Export-ToolkitEvidenceCsv -LiteralPath $path -Rows $rows -Columns @(
        'RunId','Scope','Recipient','ObservedAtLocal','ObservedAtUtc','Section','Source','SectionStatus','Reason',
        'MessageTraceId','MessageId','TraceRecipient','TraceStatus','LastEvent','LastEventUtc','Evidence')
    Write-Host ("Selected evidence exported: {0}" -f $path)
    return $path
}
function Write-ExchangeInvestigationAudit {
    param([string]$Action, [string]$Identity, [object[]]$Sections, [string]$Scope)
    $statuses = @($Sections | Group-Object Status | ForEach-Object { '{0}={1}' -f $_.Name, $_.Count })
    $incomplete = @($Sections | Where-Object Status -in @('Partial','Unavailable')).Count -gt 0
    $target = [pscustomobject]@{ Identity = $Identity; Type = 'ReadOnlyInvestigation' }
    try {
        Write-AuditRecord -Action $Action -Target $target -Result $(if ($incomplete) { 'Partial' } else { 'Success' }) `
            -Verified (-not $incomplete) -Details ("Scope={0}; Sections={1}" -f $Scope, ($statuses -join ';'))
    }
    catch { Write-Warning ('Could not append the investigation audit: ' + (Protect-EvidenceError (Get-ExceptionText $_))) }
}
function Select-MessageTraceScope {
    param([AllowEmptyCollection()][object[]]$Rows, [string]$Recipient, [string]$Status)
    $Rows | Where-Object {
        $null -ne $_ -and (-not $Recipient -or (Get-SafeProperty $_ 'RecipientAddress') -ieq $Recipient) -and
        (-not $Status -or (Get-SafeProperty $_ 'Status') -ieq $Status)
    }
}
function Get-ExchangeSelectedTraceSections {
    param($SearchResult, [AllowEmptyCollection()][object[]]$Selection = @(), [string]$Recipient,
        [hashtable]$DetailCache = @{}, [switch]$CollectDetails)
    $scope = @(Select-MessageTraceScope $Selection $Recipient '')
    $source = 'Get-MessageTraceV2 / Get-MessageTraceDetailV2'
    if (-not $SearchResult) {
        return (New-ExchangeEvidenceSection 'Selected message events' $source 'Skipped' -Reason 'No historical message selected. Delivery unconfirmed.')
    }
    if (-not $scope.Count) {
        $status = if ($SearchResult.Complete) { 'Complete' } else { 'Partial' }
        $reason = "No matching selected trace row for $Recipient. Delivery unconfirmed."
        if (-not $SearchResult.Complete) { $reason += ' ' + $SearchResult.IncompleteReason }
        return (New-ExchangeEvidenceSection 'Selected message events' $source $status -Reason $reason)
    }
    $result = if ($SearchResult.Complete) { 'Complete' } else { 'Partial' }
    $reasons = @()
    if (-not $SearchResult.Complete) { $reasons += $SearchResult.IncompleteReason }
    $items = @(foreach ($trace in $scope) {
        $key = Get-MessageTraceDetailKey $trace $SearchResult
        $entry = if ($CollectDetails) { Get-CachedMessageTraceDetail $trace $SearchResult $DetailCache }
            else { $DetailCache[$key] }
        if (-not $entry -or $entry.Status -eq 'Failed') {
            $result = 'Partial'
            $reasons += if ($entry) { $entry.Error } else { 'Delivery event detail was not requested.' }
        }
        $events = if ($entry) { @($entry.Events) }
        $events = @($events | Where-Object { $null -ne $_ })
        $last = if ($events.Count) { $events[-1] }
        $time = if ($last) { Get-MessageTraceDetailUtc $last } else { [datetime]::MinValue }
        $delivery = if (@($events | Where-Object { (Get-SafeProperty $_ 'Event') -eq 'DELIVER' }).Count) {
            'Mailbox delivery event observed for this trace and address; reading and group path are not established.'
        } else { 'Delivery unconfirmed by the selected events.' }
        [pscustomobject][ordered]@{
            MessageTraceId = Get-SafeProperty $trace 'MessageTraceId'; MessageId = Get-SafeProperty $trace 'MessageId'
            TraceRecipient = Get-SafeProperty $trace 'RecipientAddress'; TraceStatus = Get-SafeProperty $trace 'Status'
            Sender = Get-SafeProperty $trace 'SenderAddress'; SearchComplete = $SearchResult.Complete
            DetailStatus = if ($entry) { $entry.Status } else { 'NotRequested' }
            DetailObservedAtUtc = $(if ($entry) { $entry.ObservedAtUtc.ToString('o') })
            EventCount = $events.Count; Events = @($events | ForEach-Object { Get-SafeProperty $_ 'Event' }) -join ' > '
            LastEvent = Get-SafeProperty $last 'Event'
            LastEventUtc = $(if ($time -ne [datetime]::MinValue) { $time.ToString('o') })
            Finding = $delivery
        }
    })
    return (New-ExchangeEvidenceSection 'Selected message events' $source $result -Items $items -Reason ($reasons -join '; '))
}
function Read-ExchangeTraceCaseRow {
    param([AllowEmptyCollection()][object[]]$Rows, [string]$Label)
    if (-not $Rows.Count) { return }
    Write-Host "$Label (select explicitly)"
    for ($index = 0; $index -lt $Rows.Count; $index++) {
        $row = $Rows[$index]
        Write-Host ("[{0}] {1} | {2} -> {3} | {4} | {5} | {6}" -f ($index+1), (Format-MessageTraceLocalTime (Get-MessageTraceReceivedUtc $row)),
            $row.SenderAddress, $row.RecipientAddress, $row.Status, $row.MessageTraceId, $row.MessageId)
    }
    $selection = (Read-Host 'Select a trace row, 0 to skip').Trim()
    if ($selection -eq '00') { Invoke-CurrentServiceHome }
    $number = 0
    if ($selection -eq '0') { return }
    if ([int]::TryParse($selection, [ref]$number) -and $number -ge 1 -and $number -le $Rows.Count) { return $Rows[$number-1] }
    Write-Warning 'No valid trace row selected; no detail query was performed.'
}
function Invoke-ExchangeGroupTracePivot {
    param([string]$Group, [string]$Recipient, [string]$Sender)
    $source = 'Get-MessageTraceV2 / Get-MessageTraceDetailV2'
    if (-not (Get-Command Get-MessageTraceV2 -ErrorAction SilentlyContinue)) {
        return (New-ExchangeEvidenceSection 'Selected message events' $source 'Unavailable' -Reason 'Message Trace V2 is unavailable. Delivery unconfirmed.')
    }
    $key = (Read-Host 'Exchange trace GUID (preferred for large sends) or full Internet Message-ID; 0 to skip').Trim()
    if ($key -eq '00') { Invoke-CurrentServiceHome }
    if (-not $key -or $key -eq '0') { return (Get-ExchangeSelectedTraceSections -Recipient $Recipient) }
    $period = Read-MessageTracePeriod
    if (-not $period) { return (Get-ExchangeSelectedTraceSections -Recipient $Recipient) }
    $parsedId = [guid]::Empty
    $isTraceId = [guid]::TryParse($key, [ref]$parsedId)
    if (-not (Confirm-Action -Prompt 'Run a time-bounded trace for only the selected group and recipient?' -Default No)) {
        return (Get-ExchangeSelectedTraceSections -Recipient $Recipient)
    }
    $searches = @{}
    foreach ($address in @($Group,$Recipient) | Select-Object -Unique) {
        $criteria = [pscustomobject]@{
            StartUtc = $period.StartUtc; EndUtc = $period.EndUtc; SenderAddress = $Sender; RecipientAddress = $address
            MessageTraceId = if ($isTraceId) { $parsedId.ToString() } else { '' }
            MessageId = if ($isTraceId) { '' } else { $key }
            Subject = ''; SubjectFilterType = ''; Status = ''; FromIP = ''; ToIP = ''
        }
        try { $searches[$address] = @{ Search = Invoke-MessageTraceSearch $criteria; Error = '' } }
        catch { $searches[$address] = @{ Search = $null; Error = Get-ExceptionText $_ } }
    }
    $matching = @(foreach ($address in @($Group,$Recipient) | Select-Object -Unique) {
        if ($searches[$address].Search) { Select-MessageTraceScope $searches[$address].Search.Results $address '' }
    })
    # Do not offer thousands of unqualified candidates from a broad/ambiguous message ID.
    if ($matching.Count -gt 100) {
        return (New-ExchangeEvidenceSection 'Selected message events' $source 'Partial' -Reason 'More than 100 candidates. Use a narrower interval or the Exchange trace ID. Delivery unconfirmed.')
    }
    $selected = Read-ExchangeTraceCaseRow -Rows $matching -Label 'Historical message and recipient'
    $detailCache = @{}
    foreach ($address in @($Group,$Recipient) | Select-Object -Unique) {
        $entry = $searches[$address]
        if ($entry.Error) {
            New-ExchangeEvidenceSection "Selected message events ($address)" $source 'Unavailable' -Reason ("Delivery unconfirmed. " + $entry.Error)
            continue
        }
        $selection = @()
        if ($selected) {
            $matchingRows = @(Select-MessageTraceScope $entry.Search.Results $address '' | Where-Object {
                (Get-SafeProperty $_ 'MessageTraceId') -eq $selected.MessageTraceId -and
                (Get-SafeProperty $_ 'MessageId') -eq $selected.MessageId
            })
            if ($address -ieq $selected.RecipientAddress) { $selection = @($selected) }
            elseif ($matchingRows.Count) {
                $other = Read-ExchangeTraceCaseRow -Rows $matchingRows -Label "Matching trace rows for $address"
                if ($other) { $selection = @($other) }
            }
        }
        $section = Get-ExchangeSelectedTraceSections -SearchResult $entry.Search -Selection $selection -Recipient $address -DetailCache $detailCache -CollectDetails
        $section.Section = "Selected message events ($address)"
        $section
    }
}
function Get-ExchangeGroupMembershipSection {
    param($Traversal, [string]$Source)
    $stats = $Traversal.Stats
    $issues = @($Traversal.LogRows | Where-Object Status -in @('Error','Unsupported','Truncated'))
    $partial = $stats.Truncated -or $stats.ErrorNodes -or $stats.UnsupportedNodes
    $status = if (-not $partial) { 'Complete' }
        elseif (@($Traversal.LogRows | Where-Object Status -eq 'Success').Count -or $Traversal.SelectedPaths.Count) { 'Partial' }
        else { 'Unavailable' }
    $finding = if ($Traversal.SelectedPaths.Count) {
        if ($partial) { 'Found; other paths unknown' } else { 'Found' }
    } elseif ($partial) { 'Unknown' } else { 'Not found in current membership' }
    $rows = @([pscustomobject][ordered]@{
        Finding = $finding; PathCount = $Traversal.SelectedPaths.Count; CyclesSkipped = $stats.CyclesSkipped
        GroupVisits = $stats.GroupsTraversed; UniqueDeliveryTargets = $stats.UniqueRecipients; NodeLimit = $script:NestedGroupTraversalLimit
    }) + $Traversal.SelectedPaths
    foreach ($branch in @($Traversal.LogRows | Where-Object Type -eq 'DynamicDistributionGroup')) {
        $prefix = "$($branch.Path) > "
        $branchPaths = @($Traversal.SelectedPaths | Where-Object { $_.Path.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase) })
        $branchUnknown = $branch.Status -ne 'Success' -or $stats.Truncated -or @($issues | Where-Object {
            $_.Path -eq $branch.Path -or $_.Path.StartsWith($prefix, [StringComparison]::OrdinalIgnoreCase)
        }).Count -gt 0
        $rows += [pscustomobject][ordered]@{
            DynamicBranch = $branch.Path; Method = $branch.ExpansionMethod; Status = $branch.Status; MembersAtBranch = $branch.MemberCount
            Recipient = if ($branchPaths.Count -gt 0) { if ($branchUnknown) { 'Found; other paths unknown' } else { 'Yes' } }
                elseif ($branchUnknown) { 'Unknown' } else { 'No' }
            Reason = Protect-EvidenceError $branch.Message
        }
    }
    $reason = 'Point-in-time current membership, not historical delivery.'
    if ($issues.Count) { $reason += ' ' + (($issues | Select-Object -First 3 | ForEach-Object { "$($_.Identity): $($_.Message)" }) -join '; ') }
    return (New-ExchangeEvidenceSection 'Current membership' $Source $status -Items $rows -Reason $reason)
}
function Get-ExchangeGroupSenderControlsSection {
    param($Group, [string]$Sender)
    $target = ConvertTo-TargetFromExchangeRecipient $Group -ReadOnly
    $source = switch ($target.Type) {
        'DynamicDistributionGroup' { 'Get-DynamicDistributionGroup' }
        'GroupMailbox' { 'Get-UnifiedGroup' }
        default { 'Get-DistributionGroup' }
    }
    try {
        if (-not (Get-Command $source -ErrorAction SilentlyContinue)) { throw "$source is not available in this session." }
        $groups = @(Invoke-ReadWithRetry -Operation 'Read group sender controls' -ScriptBlock {
            & $source -Identity $target.Identity -ErrorAction Stop
        } | Where-Object { $null -ne $_ })
        if ($groups.Count -ne 1) { throw 'No unique live group configuration was returned.' }
        $fields = @('RequireSenderAuthenticationEnabled','AcceptMessagesOnlyFrom','AcceptMessagesOnlyFromDLMembers',
            'AcceptMessagesOnlyFromSendersOrMembers','RejectMessagesFrom','RejectMessagesFromDLMembers',
            'RejectMessagesFromSendersOrMembers','ModerationEnabled','ModeratedBy','BypassModerationFromSendersOrMembers',
            'BypassModerationFrom','BypassModerationFromDLMembers','BypassNestedModerationEnabled','SendModerationNotifications')
        $rows = @(foreach ($field in $fields) {
            if ($groups[0].PSObject.Properties[$field]) {
                [pscustomobject]@{ Setting = $field; Value = ConvertTo-StringList (Get-SafeProperty $groups[0] $field); SelectedSender = $Sender }
            }
        })
        $status = if ($rows.Count) { if ($rows.Count -eq $fields.Count) { 'Complete' } else { 'Partial' } } else { 'Unavailable' }
        New-ExchangeEvidenceSection 'Current sender controls' $source $status -Items $rows `
            -Reason 'Only returned controls are shown. An authentication flag alone does not establish whether the selected sender is allowed or bypasses moderation.'
    }
    catch { New-ExchangeEvidenceSection 'Current sender controls' $source 'Unavailable' -Reason (Get-ExceptionText $_) }
}
function Get-ExchangeUnifiedRecipientLinks {
    param($Group, $Recipient, [string]$Address)
    $target = ConvertTo-TargetFromExchangeRecipient $Group -ReadOnly
    $id = ConvertTo-PlainString (Get-SafeProperty $Recipient 'ExternalDirectoryObjectId')
    foreach ($link in @('Members','Subscribers')) {
        $source = "Get-UnifiedGroupLinks ($link)"
        try {
            if (-not (Get-Command Get-UnifiedGroupLinks -ErrorAction SilentlyContinue)) { throw 'Group link reads are unavailable in this session.' }
            $links = @(Invoke-ReadWithRetry -Operation "Read $link links for $($target.Identity)" -ScriptBlock {
                Get-UnifiedGroupLinks -Identity $target.Identity -LinkType $link -ResultSize Unlimited -ErrorAction Stop
            } | Where-Object { $null -ne $_ })
            $exists = @($links | Where-Object {
                $linkId = ConvertTo-PlainString (Get-SafeProperty $_ 'ExternalDirectoryObjectId')
                if ($id -and $linkId) { $id -ieq $linkId }
                else { $Address -ieq (ConvertTo-PlainString (Get-SafeProperty $_ 'PrimarySmtpAddress')) }
            }).Count -gt 0
            $result = [pscustomobject]@{ GroupMailbox = $target.Identity; Recipient = $Address; Link = $link; Present = $exists }
            New-ExchangeEvidenceSection 'Current membership' $source 'Complete' -Items @($result) -Reason 'Group mailbox links do not establish historical inbox delivery.'
        }
        catch { New-ExchangeEvidenceSection 'Current membership' $source 'Unavailable' -Reason ("$($target.Identity): " + (Get-ExceptionText $_)) }
    }
}
function Invoke-ExchangeGroupDeliveryInvestigation {
    param($Target)
    $types = @('MailUniversalDistributionGroup','MailUniversalSecurityGroup','MailNonUniversalGroup','RoomList','DynamicDistributionGroup','GroupMailbox')
    $group = Get-SafeProperty $Target 'Raw'
    if (-not $group) {
        $inputText = (Read-Host 'Group SMTP, GUID, alias or name (0 to cancel)').Trim()
        if (-not $inputText -or $inputText -eq '0') { return }
        if ($inputText -eq '00') { Invoke-CurrentServiceHome }
        $group = Resolve-ExchangeRecipientSearch -SearchText $inputText -AllowedRecipientTypes $types -OperationLabel 'group delivery'
    }
    if (-not $group) { Write-Warning 'No supported group was selected.'; return }
    $groupAddress = ConvertTo-PlainString (Get-SafeProperty $group 'PrimarySmtpAddress')
    if (-not $groupAddress -or (Get-SafeProperty $group 'RecipientTypeDetails') -notin $types) { throw 'Select a supported group with a primary SMTP address.' }
    $inputText = (Read-Host 'Recipient SMTP, GUID, alias or name; use smtp:address for an explicit external target (0 to cancel)').Trim()
    if (-not $inputText -or $inputText -eq '0') { return }
    if ($inputText -eq '00') { Invoke-CurrentServiceHome }
    $recipient = $null
    if ($inputText -match '^(?i:smtp:)(.+)$') {
        $address = $Matches[1]
        if (-not (Test-MessageTraceSmtpAddress $address)) { throw 'Supply a complete external SMTP address.' }
    }
    else {
        $recipient = Resolve-ExchangeRecipientSearch -SearchText $inputText -OperationLabel 'delivery recipient'
        if ($script:ExchangeSearchCancelled) { return }
        $address = ConvertTo-PlainString (Get-SafeProperty $recipient 'PrimarySmtpAddress')
        if (-not $address) { Write-Warning 'No recipient selected; use smtp:address for a literal external address.'; return }
    }
    $sender = (Read-Host 'Optional sender SMTP; Enter to skip, 0 to cancel').Trim()
    if ($sender -eq '0') { return }
    if ($sender -eq '00') { Invoke-CurrentServiceHome }
    if ($sender -and -not (Test-MessageTraceSmtpAddress $sender)) { throw 'Supply a complete sender SMTP address.' }
    Write-Host ("Group: {0} | Recipient: {1}" -f $groupAddress, $address)
    if (-not (Confirm-Action -Prompt "Read current membership (up to $($script:NestedGroupTraversalLimit) delivery nodes per source) and sender controls?" -Default No)) { return }
    $readCache = @{}
    $stored = Get-ExchangeEffectiveGroupMembers -RootGroup $group -ReadCache $readCache -DynamicSource Stored `
        -SkipUnifiedMemberCounts -SelectedRecipient $recipient -SelectedSmtp $address
    $preview = Get-ExchangeEffectiveGroupMembers -RootGroup $group -ReadCache $readCache -DynamicSource Preview `
        -SkipUnifiedMemberCounts -SelectedRecipient $recipient -SelectedSmtp $address
    $sections = @(
        Get-ExchangeGroupMembershipSection $stored 'Static membership + stored DDG membership'
        Get-ExchangeGroupMembershipSection $preview 'Static membership + DDG filter preview (not delivery membership)'
        Get-ExchangeGroupSenderControlsSection $group $sender
    )
    $unified = @($stored.UnifiedTargets + $preview.UnifiedTargets | Sort-Object PrimarySmtpAddress -Unique)
    if ($unified.Count) {
        if (Confirm-Action -Prompt "Check both Members and Subscribers links for this recipient on $($unified.Count) group mailbox target(s)?" -Default No) {
            foreach ($mailbox in $unified) { $sections += @(Get-ExchangeUnifiedRecipientLinks $mailbox $recipient $address) }
        }
        else { $sections += New-ExchangeEvidenceSection 'Current membership' 'Microsoft 365 Group links' 'Skipped' -Reason 'Members and Subscribers were not requested.' }
    }
    if (Confirm-Action -Prompt 'Pivot to a selected historical message in Message Trace V2?' -Default No) {
        $sections += @(Invoke-ExchangeGroupTracePivot $groupAddress $address $sender)
    } else { $sections += Get-ExchangeSelectedTraceSections -Recipient $address }
    $missing = @($sections | Where-Object { $_.Status -ne 'Complete' -or $_.Section -like 'Selected message events*' } |
        ForEach-Object { [pscustomobject]@{ Evidence = $_.Section; Source = $_.Source; Coverage = $_.Status; Reason = $_.Reason } })
    $sections += New-ExchangeEvidenceSection 'Missing evidence' 'Scope assessment' 'Complete' -Items $missing `
        -Reason 'Current membership cannot establish past membership or whether a specific message used a group path. SMTP acceptance, expansion, mailbox delivery and reading are separate.'
    Show-ExchangeEvidence $sections
    Write-ExchangeInvestigationAudit 'InvestigateGroupDelivery' $groupAddress $sections 'OneGroupOneRecipient'
    if (Confirm-Action -Prompt 'Export this selected group delivery case?' -Default No) {
        Export-ExchangeInvestigation 'GroupDelivery' $address $sections -Scope $groupAddress | Out-Null
    }
}
function Get-ExchangeInboxRuleSection {
    param([string]$Mailbox, [switch]$IncludeRules)
    $source = 'Get-InboxRule'
    if (-not $IncludeRules) { return (New-ExchangeEvidenceSection 'Inbox rules' $source 'Skipped' -Reason 'Rules were not requested.') }
    $command = Get-Command Get-InboxRule -ErrorAction SilentlyContinue
    if (-not $command) { return (New-ExchangeEvidenceSection 'Inbox rules' $source 'Unavailable' -Reason 'Get-InboxRule is not exposed in this session.') }
    $parameters = @{ Mailbox = $Mailbox; ErrorAction = 'Stop' }
    if ($command.Parameters -and $command.Parameters.ContainsKey('ResultSize')) { $parameters.ResultSize = 'Unlimited' }
    $status = 'Complete'
    $reason = 'Enabled rules only, including hidden rules. Configuration at collection time, not evidence these rules acted on a particular message.'
    $canReadHidden = $command.Parameters -and $command.Parameters.ContainsKey('IncludeHidden')
    if ($canReadHidden) { $parameters.IncludeHidden = $true }
    else { $status = 'Partial'; $reason = 'IncludeHidden is unsupported. Only visible enabled rules were requested.' }
    try {
        $rules = @(Invoke-ReadWithRetry -Operation 'Read selected mailbox rules' -ScriptBlock { Get-InboxRule @parameters })
    }
    catch {
        $failure = Get-ExceptionText $_
        if (-not $canReadHidden) { return (New-ExchangeEvidenceSection 'Inbox rules' $source 'Unavailable' -Reason $failure) }
        $parameters.Remove('IncludeHidden')
        $status = 'Partial'
        $reason = "Hidden rule read failed; only visible enabled rules are shown. $failure"
        try { $rules = @(Invoke-ReadWithRetry -Operation 'Read visible rules for selected mailbox' -ScriptBlock { Get-InboxRule @parameters }) }
        catch { return (New-ExchangeEvidenceSection 'Inbox rules' $source 'Unavailable' -Reason ("$failure; visible rule read failed: " + (Get-ExceptionText $_))) }
    }
    $rows = @(foreach ($rule in @($rules | Where-Object { $null -ne $_ } | Sort-Object Priority)) {
        $enabled = Get-SafeProperty $rule 'Enabled'
        if ($null -eq $enabled) { $status = 'Partial'; $reason += ' Some rules did not expose the enabled flag.'; continue }
        if (-not (Test-BooleanTrue $enabled)) { continue }
        [pscustomobject][ordered]@{
            Priority = Get-SafeProperty $rule 'Priority'; Name = ConvertTo-PlainString (Get-SafeProperty $rule 'Name')
            ForwardTo = ConvertTo-StringList (Get-SafeProperty $rule 'ForwardTo')
            ForwardAsAttachmentTo = ConvertTo-StringList (Get-SafeProperty $rule 'ForwardAsAttachmentTo')
            RedirectTo = ConvertTo-StringList (Get-SafeProperty $rule 'RedirectTo')
            MoveToFolder = ConvertTo-PlainString (Get-SafeProperty $rule 'MoveToFolder')
            DeleteMessage = Get-SafeProperty $rule 'DeleteMessage'; MarkAsRead = Get-SafeProperty $rule 'MarkAsRead'
            StopProcessingRules = Get-SafeProperty $rule 'StopProcessingRules'
        }
    })
    if (-not $parameters.ContainsKey('ResultSize') -and $rules.Count -ge 1000 -and $status -eq 'Complete') {
        $status = 'Partial'
        $reason += ' The default rule limit may have been reached.'
    }
    return (New-ExchangeEvidenceSection 'Inbox rules' $source $status -Items $rows -Reason $reason)
}
function Invoke-ExchangeMailboxInvestigation {
    param($Target, [string]$Recipient, [AllowEmptyCollection()][object[]]$TraceSections = @())
    if (-not $Target) {
        if (-not (Test-MessageTraceSmtpAddress $Recipient)) { Write-Warning 'The selected trace has no valid recipient address.'; return }
        $mailbox = Get-ExactExchangeRecipient -Identity $Recipient -Live
        if (-not $mailbox -or (Get-SafeProperty $mailbox 'RecipientTypeDetails') -notin @('UserMailbox','SharedMailbox')) {
            Write-Warning 'The selected recipient did not resolve to one supported mailbox. No forwarding or rules were queried.'
            return
        }
        $Target = ConvertTo-TargetFromExchangeRecipient $mailbox -ReadOnly
        Write-Host ("Trace recipient: {0}; selected mailbox: {1}" -f $Recipient, $Target.Identity)
        if (-not (Confirm-Action -Prompt 'Inspect forwarding for this mailbox?' -Default No)) { return }
    }
    if ($Target.Type -notin @('UserMailbox','SharedMailbox')) { throw 'Select a user or shared mailbox.' }
    if (-not $Recipient) { $Recipient = $Target.Identity }
    $sections = @($TraceSections)
    try {
        $mailboxes = @(Invoke-ReadWithRetry -Operation 'Read forwarding for selected mailbox' -ScriptBlock {
            Get-Mailbox -Identity $Target.Identity -ErrorAction Stop
        } | Where-Object { $null -ne $_ })
        if ($mailboxes.Count -ne 1) { throw 'The mailbox did not return a unique live configuration.' }
        $forwarding = Get-MailboxForwardingSummary $mailboxes[0]
        $status = if ($forwarding.Warning -or $null -eq $forwarding.DeliverToMailboxAndForward) { 'Partial' } else { 'Complete' }
        $sections += New-ExchangeEvidenceSection 'Mailbox forwarding' 'Get-Mailbox' $status -Items @($forwarding) `
            -Reason ("Configuration at collection time, not evidence it acted on the selected message. " + $forwarding.Warning)
    }
    catch { $sections += New-ExchangeEvidenceSection 'Mailbox forwarding' 'Get-Mailbox' 'Unavailable' -Reason (Get-ExceptionText $_) }
    $includeRules = Confirm-Action -Prompt 'Explicitly read enabled Inbox rules, including hidden rules when allowed, for this one mailbox?' -Default No
    $sections += Get-ExchangeInboxRuleSection -Mailbox $Target.Identity -IncludeRules:$includeRules
    Show-ExchangeEvidence $sections
    Write-ExchangeInvestigationAudit 'InvestigateDeliveredButMissing' $Target.Identity $sections 'OneMailbox'
    if (Confirm-Action -Prompt 'Export this selected mailbox case summary?' -Default No) {
        Export-ExchangeInvestigation 'DeliveryCase' $Recipient $sections -Scope $Target.Identity | Out-Null
    }
}
function Read-ExchangeResource {
    $query = (Read-Host 'Room or equipment SMTP, GUID, alias or name (0 to cancel)').Trim()
    if (-not $query -or $query -eq '0') { return }
    if ($query -eq '00') { Invoke-CurrentServiceHome }
    $resource = Resolve-ExchangeRecipientSearch -SearchText $query -AllowedRecipientTypes @('RoomMailbox','EquipmentMailbox') -OperationLabel 'resource inspector'
    if ($resource) { return (ConvertTo-TargetFromExchangeRecipient $resource -ReadOnly) }
    if (-not $script:ExchangeSearchCancelled) { Write-Warning 'No resource mailbox selected.' }
}
function Get-ExchangeResourceSnapshot {
    param($Target)
    if ($Target.Type -notin @('RoomMailbox','EquipmentMailbox')) { throw 'This inspector accepts only room and equipment mailboxes.' }
    $sections = @(try {
        $settings = @(Invoke-ReadWithRetry -Operation 'Read selected resource booking behavior' -ScriptBlock {
            Get-CalendarProcessing -Identity $Target.Identity -ErrorAction Stop
        } | Where-Object { $null -ne $_ })
        if ($settings.Count -ne 1) { throw 'No unique booking configuration was returned.' }
        $fields = @('AutomateProcessing','BookingWindowInDays','MaximumDurationInMinutes','MinimumDurationInMinutes',
            'AllowConflicts','AllowRecurringMeetings','ConflictPercentageAllowed','MaximumConflictInstances','EnforceSchedulingHorizon',
            'ScheduleOnlyDuringWorkHours','AllBookInPolicy','BookInPolicy','AllRequestInPolicy','RequestInPolicy',
            'AllRequestOutOfPolicy','RequestOutOfPolicy','ForwardRequestsToDelegates','ResourceDelegates')
        $known = @()
        $rows = @(foreach ($field in $fields) {
            $property = $settings[0].PSObject.Properties[$field]
            if ($property) {
                $known += $field
                [pscustomobject]@{ Resource = $Target.Identity; Type = $Target.Type; Setting = $field; Value = ConvertTo-StringList $property.Value }
            }
        })
        $status = if (-not $known.Count) { 'Unavailable' } elseif ($known.Count -eq $fields.Count) { 'Complete' } else { 'Partial' }
        New-ExchangeEvidenceSection 'Booking behavior' 'Get-CalendarProcessing' $status -Items $rows `
            -Reason $(if ($status -ne 'Complete') { 'Not returned: ' + (@($fields | Where-Object { $_ -notin $known }) -join ', ') } else { '' })
    }
    catch { New-ExchangeEvidenceSection 'Booking behavior' 'Get-CalendarProcessing' 'Unavailable' -Reason (Get-ExceptionText $_) })
    $folder = $null
    try {
        $folder = Get-PrimaryCalendarFolder $Target
        $rows = @(Get-CalendarPermissionEntries -Target $Target -CalendarFolder $folder -IncludeDefaultPrincipals | ForEach-Object {
            [pscustomobject]@{ Resource = $Target.Identity; Calendar = $folder.FolderPath; Principal = $_.Identity
                Rights = $_.CalendarAccessRights; Flags = $_.SharingPermissionFlags }
        })
        $sections += New-ExchangeEvidenceSection 'Calendar permissions' 'Primary calendar / Get-MailboxFolderPermission' 'Complete' -Items $rows -Reason "Folder: $($folder.FolderPath)."
    }
    catch {
        $sections += New-ExchangeEvidenceSection 'Calendar permissions' 'Primary calendar / Get-MailboxFolderPermission' `
            $(if ($folder) { 'Partial' } else { 'Unavailable' }) -Reason (Get-ExceptionText $_)
    }
    return [pscustomobject]@{ Identity = $Target.Identity; Sections = $sections }
}
function Compare-ExchangeResourceSnapshots {
    param($Left, $Right)
    for ($index = 0; $index -lt $Left.Sections.Count; $index++) {
        $a = $Left.Sections[$index]; $b = $Right.Sections[$index]
        $key = if ($index -eq 0) { 'Setting' } else { 'Principal' }
        $aMap = @{}; $bMap = @{}
        foreach ($item in $a.Items) { $aMap[$item.$key] = $item }
        foreach ($item in $b.Items) { $bMap[$item.$key] = $item }
        $fields = @($aMap.Keys) + @($bMap.Keys)
        if (-not $fields.Count) { $fields = @('(coverage)') }
        foreach ($field in @($fields | Sort-Object -Unique)) {
            $av = $aMap[$field]; $bv = $bMap[$field]
            $aText = if ($av) { if ($index -eq 0) { $av.Value } else { "$($av.Rights) | $($av.Flags)" } }
            $bText = if ($bv) { if ($index -eq 0) { $bv.Value } else { "$($bv.Rights) | $($bv.Flags)" } }
            $result = if (($index -eq 0 -and (-not $av -or -not $bv)) -or ($index -eq 1 -and ($a.Status -ne 'Complete' -or $b.Status -ne 'Complete'))) { 'Unknown' }
                elseif ($aText -ieq $bText) { 'Same' } else { 'Different' }
            [pscustomobject][ordered]@{
                Section = $a.Section; Field = $field; Left = $aText; Right = $bText; Comparison = $result
                LeftStatus = $a.Status; RightStatus = $b.Status
            }
        }
    }
}
function Invoke-ExchangeResourceInspector {
    $left = Read-ExchangeResource
    if (-not $left) { return }
    $inventory = @(Get-ExchangeResourceSnapshot $left)
    Show-ExchangeEvidence $inventory[0].Sections
    Write-ExchangeInvestigationAudit 'InspectResourceMailbox' $left.Identity $inventory[0].Sections 'OneResource'
    if (Confirm-Action -Prompt 'Compare with a second resource mailbox?' -Default No) {
        $right = Read-ExchangeResource
        if ($right) {
            if (Test-ExchangeRecipientMatch $left $right) { Write-Warning 'Choose a different room or equipment mailbox.' }
            else {
                $inventory += Get-ExchangeResourceSnapshot $right
                Show-ExchangeEvidence $inventory[1].Sections
                Compare-ExchangeResourceSnapshots $inventory[0] $inventory[1] | Format-Table -AutoSize | Out-Host
                Write-ExchangeInvestigationAudit 'InspectResourceMailbox' $right.Identity $inventory[1].Sections 'OneResource'
            }
        }
    }
    if (Confirm-Action -Prompt 'Export the inspected resource mailbox inventory (only this scope)?' -Default No) {
        $sections = @(foreach ($entry in $inventory) {
            foreach ($section in $entry.Sections) { $section.Section = "$($section.Section) ($($entry.Identity))"; $section }
        })
        Export-ExchangeInvestigation 'ResourceInventory' '' $sections -Scope ($inventory.Identity -join '; ') | Out-Null
    }
}
function Invoke-ExchangeGroupMembershipOwnershipMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        Write-Host 'Group membership and ownership' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Current assignments'
        Write-Host '[1] View members and owners'
        Write-Host '[2] Export members and owners to CSV'
        Write-Host '[7] View effective recipients (nested)'
        Write-Host ''
        Write-Host 'Membership'
        Write-Host '[3] Add member (user or mail-enabled group)'
        Write-Host '[4] Remove member (user or mail-enabled group)'
        Write-Host ''
        Write-Host 'Ownership'
        Write-Host '[5] Add owner'
        Write-Host '[6] Remove owner'
        Write-Host ''
        Show-ToolkitNavigationOptions -Service Exchange

        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Show-Assignments -Target $Target }
                '2' { Export-Assignments -Target $Target }
                '3' { Invoke-GroupMemberChange -Target $Target -Present $true }
                '4' { Invoke-GroupMemberChange -Target $Target -Present $false }
                '5' { Invoke-ExchangeGroupOwnerChange -Target $Target -Present $true }
                '6' { Invoke-ExchangeGroupOwnerChange -Target $Target -Present $false }
                '7' { Invoke-ExchangeGroupExpansionMenu -Target $Target }
                '0' { return }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default { Write-Warning 'Enter a number from 0 through 7.' }
            }
        }
        catch {
            Write-Host ("Operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-ExchangeGroupMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        Write-Host 'Exchange group administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Recipient information'
        Write-Host '[1] View recipient inspector'
        Write-Host '[2] Export recipient inspector to CSV'
        Write-Host ''
        Write-Host 'Group management'
        Write-Host '[3] Manage membership and ownership'
        Write-Host '[4] Manage sender access'
        Write-Host ''
        Write-Host 'Addressing'
        Write-Host '[5] Manage GAL visibility'
        Write-Host '[6] Manage email addresses'
        Write-Host ''
        Write-Host '[7] Select another Exchange recipient'
        Write-Host '[8] Investigate group delivery'
        Show-ToolkitNavigationOptions -Service Exchange

        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Show-RecipientInspector -Target $Target | Out-Null }
                '2' { Export-RecipientInspector -Target $Target }
                '3' { Invoke-ExchangeGroupMembershipOwnershipMenu -Target $Target }
                '4' { Invoke-ExchangeGroupSenderAccessMenu -Target $Target }
                '5' { Invoke-RecipientGalMenu -Target $Target }
                '6' { Invoke-RecipientEmailAddressMenu -Target $Target }
                '7' { return 'Back' }
                '8' { Invoke-ExchangeGroupDeliveryInvestigation -Target $Target }
                '0' { return 'Back' }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default { Write-Warning 'Enter a number from 0 through 8.' }
            }
        }
        catch {
            Write-Host ("Operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-MailboxDelegatesMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        Write-Host 'Mailbox delegates' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Current access'
        Write-Host '[1] View current delegates'
        Write-Host '[2] Export current delegates to CSV'
        Write-Host ''
        Write-Host 'Delegate changes'
        Write-Host '[3] Grant mailbox permission'
        Write-Host '[4] Revoke mailbox permission'
        Write-Host ''
        Show-ToolkitNavigationOptions -Service Exchange

        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Show-Assignments -Target $Target }
                '2' { Export-Assignments -Target $Target }
                '3' { Invoke-MailboxPermissionUserChange -Target $Target -Present $true }
                '4' { Invoke-MailboxPermissionUserChange -Target $Target -Present $false }
                '0' { return }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default { Write-Warning 'Enter a number from 0 through 4.' }
            }
        }
        catch {
            Write-Host ("Operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-SharedMailboxMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        Write-Host 'Shared mailbox administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Recipient information'
        Write-Host '[1] View recipient and mailbox inspector'
        Write-Host '[2] Export recipient and mailbox inspector to CSV'
        Write-Host ''
        Write-Host 'Mailbox management'
        Write-Host '[3] Manage delegates'
        Write-Host '[4] Manage sent-item copies'
        Write-Host ''
        Write-Host 'Addressing'
        Write-Host '[5] Manage GAL visibility'
        Write-Host '[6] Manage email addresses'
        Write-Host ''
        Write-Host '[7] Select another Exchange recipient'
        Write-Host '[8] Investigate delivered-but-missing mail'
        Show-ToolkitNavigationOptions -Service Exchange

        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Show-RecipientInspector -Target $Target | Out-Null }
                '2' { Export-RecipientInspector -Target $Target }
                '3' { Invoke-MailboxDelegatesMenu -Target $Target }
                '4' { Invoke-SharedMailboxSentItemCopiesMenu -Target $Target }
                '5' { Invoke-RecipientGalMenu -Target $Target }
                '6' { Invoke-RecipientEmailAddressMenu -Target $Target }
                '7' { return 'Back' }
                '8' { Invoke-ExchangeMailboxInvestigation -Target $Target }
                '0' { return 'Back' }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default { Write-Warning 'Enter a number from 0 through 8.' }
            }
        }
        catch {
            Write-Host ("Operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-AddressOnlyRecipientMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        Write-Host 'Mail-enabled recipient administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Recipient information'
        Write-Host '[1] View recipient inspector'
        Write-Host '[2] Export recipient inspector to CSV'
        Write-Host ''
        Write-Host 'Addressing'
        Write-Host '[3] Manage GAL visibility'
        Write-Host '[4] Manage email addresses'
        Write-Host ''
        Write-Host '[5] Select another Exchange recipient'
        Show-ToolkitNavigationOptions -Service Exchange
        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Show-RecipientInspector -Target $Target | Out-Null }
                '2' { Export-RecipientInspector -Target $Target }
                '3' { Invoke-RecipientGalMenu -Target $Target }
                '4' { Invoke-RecipientEmailAddressMenu -Target $Target }
                '5' { return 'Back' }
                '0' { return 'Back' }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default { Write-Warning 'Enter a number from 0 through 5.' }
            }
        }
        catch {
            Write-Host ("Operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-TargetMenu {
    param([Parameter(Mandatory = $true)]$Target)

    if ($Target.Type -eq 'UserMailbox') {
        return (Invoke-UserMailboxMenu -Target $Target)
    }
    if ($Target.Type -eq 'SharedMailbox') {
        return (Invoke-SharedMailboxMenu -Target $Target)
    }
    if ($Target.Type -in @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup')) {
        return (Invoke-ExchangeGroupMenu -Target $Target)
    }
    if ($Target.Type -in @('MailUser', 'MailContact')) {
        return (Invoke-AddressOnlyRecipientMenu -Target $Target)
    }

    while ($true) {
        Show-CurrentTargetBanner -Target $Target
        Write-Host '[1] View current members/delegates'
        Write-Host '[2] Export current members/delegates to CSV'
        Write-Host '[3] Add member or grant permission'
        Write-Host '[4] Remove member or revoke permission'
        Write-Host '[5] Select another Exchange recipient'
        Show-ToolkitNavigationOptions -Service Exchange

        try {
            switch (Read-Host 'Selection') {
                '1' { Show-Assignments -Target $Target }
                '2' { Export-Assignments -Target $Target }
                '3' {
                    if ($Target.Type -eq 'SharedMailbox') {
                        Invoke-MailboxPermissionUserChange -Target $Target -Present $true
                    }
                    else {
                        Invoke-GroupMemberChange -Target $Target -Present $true
                    }
                }
                '4' {
                    if ($Target.Type -eq 'SharedMailbox') {
                        Invoke-MailboxPermissionUserChange -Target $Target -Present $false
                    }
                    else {
                        Invoke-GroupMemberChange -Target $Target -Present $false
                    }
                }
                '5' { return 'Back' }
                '0' { return 'Back' }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default { Write-Warning 'Enter 0, 1, 2, 3, 4, or 5.' }
            }
        }
        catch {
            Write-Host ("Operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-ExistingTargetSelection {
    while ($true) {
        Write-Host ''
        $identity = Read-Host 'Exchange recipient name, partial name, email address, UPN, alias, or object ID (0/00 for Exchange menu)'
        if ($identity -eq '0') { return 'Back' }
        if ($identity -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        if ([string]::IsNullOrWhiteSpace($identity)) { continue }

        try {
            $target = Resolve-ExchangeTargetObject -Identity $identity.Trim()
            if (-not $target) {
                if ($script:ExchangeSearchCancelled) {
                    continue
                }
                Write-Host ("No supported mail-enabled Exchange recipient was found for '{0}'." -f $identity.Trim()) -ForegroundColor Red
                Write-Host 'Check the spelling, email address, alias, or object ID and try again.' -ForegroundColor Yellow
                Write-Host 'If you intended to manage a non-mail-enabled Entra security group, that requires Microsoft Graph and must be done manually in the Microsoft Entra admin center.' -ForegroundColor Cyan
                continue
            }

            Show-TargetSummary -Target $target
            if (-not $target.Supported) {
                Write-Host ("Read/write management is unavailable: {0}" -f $target.ReadOnlyReason) -ForegroundColor Yellow
                continue
            }

            $menuResult = Invoke-TargetMenu -Target $target
            if ($menuResult -eq 'Exit') { return 'Exit' }
            if ($menuResult -eq 'MainMenu') { return 'Back' }
        }
        catch {
            Write-Host ("Lookup failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-MailFlowDiagnosticRead {
    param(
        [Parameter(Mandatory = $true)][string]$Category,
        [Parameter(Mandatory = $true)][string]$CommandName,
        [Parameter(Mandatory = $true)][scriptblock]$ScriptBlock
    )

    if (-not (Get-Command -Name $CommandName -ErrorAction SilentlyContinue)) {
        return [pscustomobject]@{
            Category = $Category
            Items    = @()
            Error    = ("Command '{0}' is unavailable in the current Exchange session." -f $CommandName)
        }
    }
    try {
        $items = @(Invoke-ReadWithRetry -Operation ("Read {0}" -f $Category) -ScriptBlock $ScriptBlock)
        return [pscustomobject]@{ Category = $Category; Items = $items; Error = '' }
    }
    catch {
        return [pscustomobject]@{ Category = $Category; Items = @(); Error = (Get-ExceptionText -ErrorRecord $_) }
    }
}
function Get-MailFlowDiagnosticSnapshot {
    Write-Host 'Reading Exchange Online mail-flow configuration...' -ForegroundColor Cyan
    $sections = New-Object System.Collections.Generic.List[object]
    $sections.Add((Invoke-MailFlowDiagnosticRead -Category 'Organization transport settings' -CommandName 'Get-TransportConfig' -ScriptBlock {
        Get-TransportConfig -ErrorAction Stop
    }))
    $sections.Add((Invoke-MailFlowDiagnosticRead -Category 'Accepted domains' -CommandName 'Get-AcceptedDomain' -ScriptBlock {
        Get-AcceptedDomain -ErrorAction Stop
    }))
    $sections.Add((Invoke-MailFlowDiagnosticRead -Category 'Remote domains' -CommandName 'Get-RemoteDomain' -ScriptBlock {
        Get-RemoteDomain -ErrorAction Stop
    }))
    $sections.Add((Invoke-MailFlowDiagnosticRead -Category 'Inbound connectors' -CommandName 'Get-InboundConnector' -ScriptBlock {
        Get-InboundConnector -ErrorAction Stop
    }))
    $sections.Add((Invoke-MailFlowDiagnosticRead -Category 'Outbound connectors' -CommandName 'Get-OutboundConnector' -ScriptBlock {
        Get-OutboundConnector -ErrorAction Stop
    }))
    $sections.Add((Invoke-MailFlowDiagnosticRead -Category 'Transport rules' -CommandName 'Get-TransportRule' -ScriptBlock {
        Get-TransportRule -ErrorAction Stop
    }))
    $sections.Add((Invoke-MailFlowDiagnosticRead -Category 'DKIM signing' -CommandName 'Get-DkimSigningConfig' -ScriptBlock {
        Get-DkimSigningConfig -ErrorAction Stop
    }))
    return @($sections.ToArray())
}
function Show-MailFlowDiagnosticSection {
    param(
        [Parameter(Mandatory = $true)][string]$Category,
        [Parameter(Mandatory = $true)][AllowEmptyCollection()][object[]]$Items,
        [string]$ErrorMessage = ''
    )

    $Items = @($Items | Where-Object { $null -ne $_ })
    Write-Host ''
    Write-Host $Category -ForegroundColor Cyan
    if ($ErrorMessage) {
        Write-Host ("Unavailable: {0}" -f $ErrorMessage) -ForegroundColor Red
        return
    }
    if ($Items.Count -eq 0) {
        Write-Host 'No configuration objects were returned.' -ForegroundColor Yellow
        return
    }

    switch ($Category) {
        'Organization transport settings' {
            $Items | Select-Object MaxSendSize, MaxReceiveSize, MaxRecipientEnvelopeLimit, ExternalPostmasterAddress, JournalingReportNdrTo, SafetyNetHoldTime | Format-List | Out-Host
        }
        'Accepted domains' {
            $Items | Select-Object Name, DomainName, DomainType, Default, AddressBookEnabled, OutboundOnly | Format-Table -AutoSize | Out-Host
        }
        'Remote domains' {
            $Items | Select-Object Name, DomainName, AllowedOOFType, AutoReplyEnabled, AutoForwardEnabled, DeliveryReportEnabled, NDREnabled, TNEFEnabled, TrustedMailInboundEnabled, TrustedMailOutboundEnabled | Format-Table -AutoSize | Out-Host
        }
        'Inbound connectors' {
            $Items | Select-Object Name, Enabled, ConnectorType, SenderDomains, SenderIPAddresses, RequireTls, RestrictDomainsToCertificate, RestrictDomainsToIPAddresses, TlsSenderCertificateName | Format-Table -Wrap -AutoSize | Out-Host
        }
        'Outbound connectors' {
            $Items | Select-Object Name, Enabled, ConnectorType, RecipientDomains, SmartHosts, UseMXRecord, TlsSettings, TlsDomain, RouteAllMessagesViaOnPremises | Format-Table -Wrap -AutoSize | Out-Host
        }
        'Transport rules' {
            $Items | Sort-Object Priority | Select-Object Priority, Name, State, Mode, Comments | Format-Table -Wrap -AutoSize | Out-Host
        }
        'DKIM signing' {
            $Items | Select-Object Domain, Enabled, Status, Selector1CNAME, Selector2CNAME | Format-Table -Wrap -AutoSize | Out-Host
        }
        default {
            $Items | Format-List | Out-Host
        }
    }
}
function ConvertTo-MailFlowDiagnosticExportRows {
    param([Parameter(Mandatory = $true)][object[]]$Sections)

    $rows = New-Object System.Collections.Generic.List[object]
    foreach ($section in $Sections) {
        if ($section.Error) {
            $rows.Add([pscustomobject][ordered]@{
                Category = $section.Category; ObjectName = ''; ObjectIdentity = ''; Property = 'CollectionError'
                Value = $section.Error; CollectedAtLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
                CollectedAtUtc = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
            })
            continue
        }
        if (@($section.Items).Count -eq 0) {
            $rows.Add([pscustomobject][ordered]@{
                Category = $section.Category; ObjectName = ''; ObjectIdentity = ''; Property = 'ObjectCount'
                Value = '0'; CollectedAtLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
                CollectedAtUtc = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
            })
            continue
        }
        foreach ($item in @($section.Items)) {
            $objectName = ConvertTo-PlainString (Get-SafeProperty -InputObject $item -Name 'Name')
            if (-not $objectName) {
                $objectName = ConvertTo-PlainString (Get-SafeProperty -InputObject $item -Name 'Domain')
            }
            $objectIdentity = ConvertTo-PlainString (Get-SafeProperty -InputObject $item -Name 'Identity')
            foreach ($property in $item.PSObject.Properties) {
                if ($property.Name -match '^(RunspaceId|PSComputerName|PSShowComputerName)$') { continue }
                $rows.Add([pscustomobject][ordered]@{
                    Category         = $section.Category
                    ObjectName       = $objectName
                    ObjectIdentity   = $objectIdentity
                    Property         = $property.Name
                    Value            = ConvertTo-StringList $property.Value
                    CollectedAtLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
                    CollectedAtUtc   = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
                })
            }
        }
    }
    return @($rows.ToArray())
}
function Export-MailFlowDiagnosticSnapshot {
    $sections = @(Get-MailFlowDiagnosticSnapshot)
    $rows = @(ConvertTo-MailFlowDiagnosticExportRows -Sections $sections)
    Initialize-OutputDirectories
    $path = Join-Path $script:ExportDirectory ('MailFlowDiagnostics-{0}.csv' -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $rows | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    $auditTarget = [pscustomobject]@{
        Type = 'Organization'; DisplayName = 'Exchange Online mail flow'; Identity = $script:ExchangeTenantId
        ObjectId = $script:ExchangeTenantId; SearchText = ''
    }
    $failedSections = @($sections | Where-Object { $_.Error }).Count
    Write-AuditRecord -Action 'ExportMailFlowDiagnostics' -Target $auditTarget -Result $(if ($failedSections -eq 0) { 'Success' } else { 'PartialSuccess' }) -Verified ($failedSections -eq 0) -Details ("Path={0}; Rows={1}; FailedSections={2}" -f $path, $rows.Count, $failedSections)
    Write-Host ("Mail-flow diagnostic export created: {0}" -f $path) -ForegroundColor Green
    if ($failedSections -gt 0) {
        Write-Warning ("{0} section(s) could not be collected. Their error messages are included in the CSV." -f $failedSections)
    }
}
function Invoke-MailFlowDiagnosticsMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'Exchange mail-flow diagnostics (read-only)' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Organization and domains'
        Write-Host '[1] Organization transport settings'
        Write-Host '[2] Accepted domains'
        Write-Host '[3] Remote domains'
        Write-Host ''
        Write-Host 'Connectors and routing'
        Write-Host '[4] Inbound connectors'
        Write-Host '[5] Outbound connectors'
        Write-Host '[6] Transport rules'
        Write-Host ''
        Write-Host 'Authentication and export'
        Write-Host '[7] DKIM signing configuration'
        Write-Host '[8] Export complete mail-flow configuration'
        Write-Host ''
        Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Exchange Online administration'
        $selection = (Read-Host 'Selection').Trim()
        if ($selection -eq '0') { return }
        if ($selection -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        if ($selection -eq '8') {
            Export-MailFlowDiagnosticSnapshot
            continue
        }

        $definition = switch ($selection) {
            '1' { @{ Category = 'Organization transport settings'; Command = 'Get-TransportConfig'; Script = { Get-TransportConfig -ErrorAction Stop } } }
            '2' { @{ Category = 'Accepted domains'; Command = 'Get-AcceptedDomain'; Script = { Get-AcceptedDomain -ErrorAction Stop } } }
            '3' { @{ Category = 'Remote domains'; Command = 'Get-RemoteDomain'; Script = { Get-RemoteDomain -ErrorAction Stop } } }
            '4' { @{ Category = 'Inbound connectors'; Command = 'Get-InboundConnector'; Script = { Get-InboundConnector -ErrorAction Stop } } }
            '5' { @{ Category = 'Outbound connectors'; Command = 'Get-OutboundConnector'; Script = { Get-OutboundConnector -ErrorAction Stop } } }
            '6' { @{ Category = 'Transport rules'; Command = 'Get-TransportRule'; Script = { Get-TransportRule -ErrorAction Stop } } }
            '7' { @{ Category = 'DKIM signing'; Command = 'Get-DkimSigningConfig'; Script = { Get-DkimSigningConfig -ErrorAction Stop } } }
            default { $null }
        }
        if (-not $definition) {
            Write-Warning 'Enter a number from 0 through 8.'
            continue
        }
        $section = Invoke-MailFlowDiagnosticRead -Category $definition.Category -CommandName $definition.Command -ScriptBlock $definition.Script
        Show-MailFlowDiagnosticSection -Category $section.Category -Items @($section.Items) -ErrorMessage $section.Error
    }
}
function Read-BulkCsvPath {
    param([Parameter(Mandatory = $true)][string]$Purpose)

    while ($true) {
        $path = (Read-Host ("CSV path for {0} (0 to cancel)" -f $Purpose)).Trim().Trim('"')
        if ($path -eq '00') { Invoke-ToolkitNavigation -Destination ExchangeHome }
        if ($path -eq '0') { return '' }
        if (-not $path) {
            Write-Warning 'Enter a CSV path or 0 to cancel.'
            continue
        }
        if (-not (Test-Path -LiteralPath $path -PathType Leaf)) {
            Write-Warning ("CSV file not found: {0}" -f $path)
            continue
        }
        return (Resolve-Path -LiteralPath $path).Path
    }
}
function Assert-BulkCsvColumns {
    param(
        [Parameter(Mandatory = $true)]$Rows,
        [Parameter(Mandatory = $true)][string[]]$RequiredColumns,
        [Parameter(Mandatory = $true)][string]$ExpectedColumns
    )

    if (@($Rows).Count -eq 0) {
        throw 'The CSV contains no data rows.'
    }

    foreach ($column in $RequiredColumns) {
        if (-not $Rows[0].PSObject.Properties[$column]) {
            throw ("The CSV is missing required column '{0}'. Expected: {1}" -f $column, $ExpectedColumns)
        }
    }
}
function ConvertTo-BulkBoolean {
    param(
        $Value,
        [Parameter(Mandatory = $true)][string]$ColumnName,
        [bool]$DefaultValue = $false,
        [switch]$AllowBlank
    )

    $text = (ConvertTo-PlainString $Value).Trim()
    if (-not $text) {
        if ($AllowBlank) { return $DefaultValue }
        throw ("Column '{0}' requires True or False." -f $ColumnName)
    }

    switch -Regex ($text) {
        '^(?i:true|yes|y|1)$' { return $true }
        '^(?i:false|no|n|0)$' { return $false }
        default { throw ("Column '{0}' contains '{1}'. Use True or False." -f $ColumnName, $text) }
    }
}
function ConvertTo-BulkAction {
    param([Parameter(Mandatory = $true)]$Value)

    $action = (ConvertTo-PlainString $Value).Trim()
    if ($action -match '^(?i:add)$') { return 'Add' }
    if ($action -match '^(?i:remove)$') { return 'Remove' }
    throw ("Action '{0}' is invalid. Use Add or Remove." -f $action)
}
function Get-BulkRecipientKey {
    param([Parameter(Mandatory = $true)]$Recipient)

    $objectId = (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'ObjectId')).Trim()
    if (-not $objectId) {
        $objectId = (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'ExternalDirectoryObjectId')).Trim()
    }
    if ($objectId) { return 'id:' + $objectId.ToLowerInvariant() }

    $identity = (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'Identity')).Trim()
    if (-not $identity) {
        $identity = (ConvertTo-PlainString (Get-SafeProperty -InputObject $Recipient -Name 'PrimarySmtpAddress')).Trim()
    }
    return 'identity:' + $identity.ToLowerInvariant()
}
function Resolve-ExchangeCsvRecipient {
    param(
        [Parameter(Mandatory = $true)][string]$Identity,
        [Parameter(Mandatory = $true)][string[]]$AllowedRecipientTypes,
        [Parameter(Mandatory = $true)][string]$OperationLabel,
        [switch]$AsTarget,
        [hashtable]$GroupAuthorityCache
    )

    $search = $Identity.Trim()
    if (-not $search) {
        throw ("A {0} identity is required." -f $OperationLabel)
    }

    $exactMatches = @(Get-ExchangeRecipientDirectoryExactMatches -SearchText $search)
    $recipient = if ($exactMatches.Count -eq 1) { $exactMatches[0] } else { $null }
    if (-not $recipient -and $exactMatches.Count -eq 0) {
        $recipient = Get-ExactExchangeRecipient -Identity $search
    }
    if (-not $recipient) {
        if ($exactMatches.Count -gt 1) {
            throw ("'{0}' is ambiguous. Use a unique primary SMTP address, UPN, alias, or object ID." -f $search)
        }
    }

    if (-not $recipient) {
        throw ("No exact Exchange recipient was found for '{0}'." -f $search)
    }

    $type = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'RecipientTypeDetails')
    if ($type -notin $AllowedRecipientTypes) {
        throw ("'{0}' resolved as '{1}', which is not valid for {2}." -f $search, $type, $OperationLabel)
    }

    if ($AsTarget) {
        $target = ConvertTo-TargetFromExchangeRecipient -Recipient $recipient -GroupAuthorityCache $GroupAuthorityCache
        $target.SearchText = $search
        if (-not $target.Supported) {
            throw $target.ReadOnlyReason
        }
        return $target
    }

    $smtpAddress = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'PrimarySmtpAddress')
    if (-not $smtpAddress) {
        throw ("'{0}' resolved without a usable primary SMTP address." -f $search)
    }

    return [pscustomobject]@{
        DisplayName = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'DisplayName')
        Identity    = $smtpAddress
        ObjectId    = ConvertTo-PlainString (Get-SafeProperty -InputObject $recipient -Name 'ExternalDirectoryObjectId')
        Type        = $type
        SearchText  = $search
        Raw         = $recipient
    }
}
function Export-BulkExchangeRows {
    param(
        [Parameter(Mandatory = $true)]$Rows,
        [Parameter(Mandatory = $true)][string]$Prefix
    )

    Initialize-OutputDirectories
    $path = Get-UniqueMessageTraceExportPath -BaseName $Prefix
    $Rows | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    Write-Host ("CSV created: {0}" -f $path) -ForegroundColor Green
    return $path
}
function Show-BulkExchangePreflight {
    param(
        [Parameter(Mandatory = $true)]$Rows,
        [Parameter(Mandatory = $true)][string]$Prefix
    )

    Write-Host ''
    Write-Host 'Bulk Exchange preflight' -ForegroundColor Cyan
    $Rows | Select-Object RowNumber, TargetIdentity, SubjectIdentity, Action, Permissions, CurrentState, PlannedChange, Status, Message |
        Format-Table -AutoSize -Wrap | Out-Host

    return Export-BulkExchangeRows -Rows ($Rows | Select-Object RowNumber, TargetDisplayName, TargetIdentity, TargetType, SubjectDisplayName, SubjectIdentity, SubjectType, Action, Permissions, AutoMapping, CurrentState, PlannedChange, Status, Message) -Prefix ($Prefix + '-Preflight')
}
function Get-BulkGroupMemberSnapshot {
    param($Group, [hashtable]$Cache)
    $key = Get-BulkRecipientKey $Group
    if (-not $Cache.ContainsKey($key)) {
        try {
            $members = @(Invoke-ReadWithRetry -Operation "Inspect current members of $($Group.Identity)" -ScriptBlock {
                Get-DistributionGroupMember -Identity $Group.Identity -ResultSize Unlimited -ErrorAction Stop
            } | Where-Object { $null -ne $_ })
            $ids = @{}
            $smtpIndex = @{}
            foreach ($member in $members) {
                $id = ConvertTo-PlainString (Get-SafeProperty $member 'ExternalDirectoryObjectId')
                $smtp = (ConvertTo-PlainString (Get-SafeProperty $member 'PrimarySmtpAddress')).Trim()
                if (-not $id -and -not $smtp) { throw 'A group member has no usable identity; membership cannot be established safely.' }
                if ($id) { $ids[$id] = $true }
                if ($smtp) {
                    if (-not $smtpIndex.ContainsKey($smtp)) { $smtpIndex[$smtp] = @{ Known = @{}; Unidentified = $false } }
                    if ($id) { $smtpIndex[$smtp].Known[$id] = $true }
                    else { $smtpIndex[$smtp].Unidentified = $true }
                }
            }
            $Cache[$key] = @{ Items = $members; Ids = $ids; Smtp = $smtpIndex; Error = $null }
        }
        catch {
            if (Test-ToolkitNavigationException $_) { throw }
            $Cache[$key] = @{ Error = $_ }
        }
    }
    if ($Cache[$key].Error) { throw $Cache[$key].Error }
    return $Cache[$key]
}
function Test-BulkMemberPresent {
    param($Snapshot, $Subject)
    if ($Subject.ObjectId -and $Snapshot.Ids.ContainsKey($Subject.ObjectId)) { return $true }
    $entry = $Snapshot.Smtp[$Subject.Identity.Trim()]
    if (-not $entry) { return $false }
    if ($Subject.ObjectId) { return ($entry.Unidentified -and $entry.Known.Count -eq 0) }
    if ($entry.Known.Count -gt 1) { throw 'The SMTP address identifies more than one member. Use a stable identity.' }
    return $true
}
function Test-BulkProposedGroupCycle {
    param([Parameter(Mandatory = $true)]$Rows, [hashtable]$MemberCache = @{})

    $adjacency = @{}
    $groupObjects = @{}
    $knownSmtp = @{}
    $candidateRows = @($Rows | Where-Object {
        $_.Status -eq 'Ready' -and $_.Action -eq 'Add' -and (Test-StaticMailEnabledGroupType -RecipientType $_.SubjectObject.Type)
    })

    foreach ($row in $candidateRows) {
        $parentKey = Get-BulkRecipientKey -Recipient $row.TargetObject
        $childKey = Get-BulkRecipientKey -Recipient $row.SubjectObject
        $groupObjects[$parentKey] = $row.TargetObject
        $groupObjects[$childKey] = $row.SubjectObject
    }
    foreach ($group in $groupObjects.Values) {
        if (-not $group.ObjectId -or -not $group.Identity) { continue }
        if (-not $knownSmtp.ContainsKey($group.Identity)) { $knownSmtp[$group.Identity] = @{} }
        $knownSmtp[$group.Identity][$group.ObjectId] = Get-BulkRecipientKey $group
    }

    # Build the current nested-group graph reachable from every group involved
    # in the proposed additions. This detects cycles that use a mixture of
    # existing Exchange nesting and several new CSV edges.
    $queue = New-Object System.Collections.Queue
    foreach ($group in @($groupObjects.Values)) {
        $queue.Enqueue($group)
    }
    $visitedGroups = @{}
    while ($queue.Count -gt 0) {
        $group = $queue.Dequeue()
        $groupKey = Get-BulkRecipientKey -Recipient $group
        if ($visitedGroups.ContainsKey($groupKey)) { continue }
        $visitedGroups[$groupKey] = $true
        if ($visitedGroups.Count -gt $script:NestedGroupTraversalLimit) {
            throw ("Bulk nested-group validation exceeded the safety limit of {0} groups." -f $script:NestedGroupTraversalLimit)
        }

        if (-not $adjacency.ContainsKey($groupKey)) {
            $adjacency[$groupKey] = New-Object System.Collections.Generic.List[string]
        }
        $members = (Get-BulkGroupMemberSnapshot -Group $group -Cache $MemberCache).Items
        foreach ($member in $members) {
            $memberType = ConvertTo-PlainString (Get-SafeProperty -InputObject $member -Name 'RecipientTypeDetails')
            if (-not (Test-StaticMailEnabledGroupType -RecipientType $memberType)) { continue }
            $memberRecord = [pscustomobject]@{
                Identity = ConvertTo-PlainString (Get-SafeProperty -InputObject $member -Name 'PrimarySmtpAddress')
                ObjectId = ConvertTo-PlainString (Get-SafeProperty -InputObject $member -Name 'ExternalDirectoryObjectId')
                Type     = $memberType
            }
            $memberKey = Get-BulkRecipientKey -Recipient $memberRecord
            if (-not $memberRecord.ObjectId -and $knownSmtp.ContainsKey($memberRecord.Identity)) {
                $ids = $knownSmtp[$memberRecord.Identity]
                if ($ids.Count -gt 1) { throw 'A nested-group projection is ambiguous and could conceal a cycle.' }
                $memberKey = @($ids.Values)[0]
                $memberRecord = $groupObjects[$memberKey]
            }
            if (-not $adjacency[$groupKey].Contains($memberKey)) {
                $adjacency[$groupKey].Add($memberKey)
            }
            if (-not $groupObjects.ContainsKey($memberKey)) {
                $groupObjects[$memberKey] = $memberRecord
            }
            if (-not $visitedGroups.ContainsKey($memberKey)) {
                $queue.Enqueue($memberRecord)
            }
        }
    }

    # Overlay every proposed CSV edge after the current graph is loaded.
    foreach ($row in $candidateRows) {
        $parentKey = Get-BulkRecipientKey -Recipient $row.TargetObject
        $childKey = Get-BulkRecipientKey -Recipient $row.SubjectObject
        if (-not $adjacency.ContainsKey($parentKey)) {
            $adjacency[$parentKey] = New-Object System.Collections.Generic.List[string]
        }
        if (-not $adjacency[$parentKey].Contains($childKey)) {
            $adjacency[$parentKey].Add($childKey)
        }
    }

    foreach ($row in $candidateRows) {
        $parentKey = Get-BulkRecipientKey -Recipient $row.TargetObject
        $childKey = Get-BulkRecipientKey -Recipient $row.SubjectObject
        $pathQueue = New-Object System.Collections.Queue
        $visited = @{}
        $pathQueue.Enqueue($childKey)
        while ($pathQueue.Count -gt 0) {
            $node = [string]$pathQueue.Dequeue()
            if ($node -eq $parentKey) { return $true }
            if ($visited.ContainsKey($node)) { continue }
            $visited[$node] = $true
            if ($adjacency.ContainsKey($node)) {
                foreach ($nextNode in @($adjacency[$node])) {
                    $pathQueue.Enqueue($nextNode)
                }
            }
        }
    }

    return $false
}
function Invoke-BulkExchangeGroupApply {
    param($Batch, $Rows, [ValidateSet('Member','Owner')][string]$Step, [bool]$StopOnFailure)
    $operation = if ($Step -eq 'Member') { 'ExchangeGroupMembers' } else { 'ExchangeGroupOwners' }
    $stopped = $false
    foreach ($item in $Rows) {
        $present = $item.Action -eq 'Add'
        $requested = if ($present) { 'Present' } else { 'Absent' }
        if ($stopped) { $outcome = New-ExchangeChangeOutcome $Step $item.CurrentState $requested $null $null 'NotAttempted' 'Stopped after a previous row.' }
        else {
            try {
                if ($Step -eq 'Member') {
                    $outcome = Set-ExchangeGroupMemberSafe -Target $item.TargetObject -Subject $item.SubjectObject -Present $present -DeferAudit
                }
                else {
                    $outcome = Set-ExchangeGroupOwnerSafe -Target $item.TargetObject -Subject $item.SubjectObject -Present $present -DeferAudit
                }
            }
            catch { $outcome = New-ExchangeChangeOutcome $Step $item.CurrentState $requested $null $false 'Failed' (Get-ExceptionText $_) }
        }
        Add-ToolkitBatchStep -Batch $Batch -RowNumber $item.RowNumber -Operation $operation -Step $Step `
            -Target $item.TargetObject -Subject $item.SubjectObject -Outcome $outcome -AuditAction ($item.Action + $Step)
        $row = [ordered]@{ RowNumber = $item.RowNumber; TargetGroup = $item.TargetIdentity }
        $row[$Step + 'Identity'] = $item.SubjectIdentity
        $row.Action = $item.Action; $row.Result = $outcome.Result; $row.Verified = $outcome.Verified
        $row.Message = Protect-EvidenceError $outcome.Reason; $row.CorrelationId = $outcome.CorrelationId; $row.BatchId = $Batch.Id
        [pscustomobject]$row
        if ($StopOnFailure -and $outcome.Result -in @('Failed','VerificationFailed')) { $stopped = $true }
    }
}
function Invoke-BulkExchangeGroupMemberImport {
    $csvPath = Read-BulkCsvPath -Purpose 'Exchange group member changes'
    if (-not $csvPath) { return }

    $rows = @(Import-Csv -LiteralPath $csvPath)
    Assert-BulkCsvColumns -Rows $rows -RequiredColumns @('TargetGroup', 'MemberIdentity', 'Action') -ExpectedColumns 'TargetGroup,MemberIdentity,Action'

    Write-Host ("Validating {0} group-member row(s) before any writes..." -f $rows.Count) -ForegroundColor Cyan
    $preflight = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $authorityCache = @{}
    $memberCache = @{}
    $resolvedGroups = @{}
    $rowNumber = 1
    foreach ($row in $rows) {
        $rowNumber++
        $targetInput = (ConvertTo-PlainString (Get-SafeProperty $row 'TargetGroup')).Trim()
        $subjectInput = (ConvertTo-PlainString (Get-SafeProperty $row 'MemberIdentity')).Trim()
        $actionInput = (ConvertTo-PlainString (Get-SafeProperty $row 'Action')).Trim()
        $status = 'Ready'
        $message = ''
        $target = $null
        $subject = $null
        $action = $actionInput
        $currentState = 'Unknown'
        $plannedChange = ''

        try {
            $action = ConvertTo-BulkAction -Value $actionInput
            if (-not $resolvedGroups.ContainsKey($targetInput)) {
                try {
                    $group = Resolve-ExchangeCsvRecipient -Identity $targetInput -AllowedRecipientTypes @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup') `
                        -OperationLabel 'group-member target' -AsTarget -GroupAuthorityCache $authorityCache
                    $resolvedGroups[$targetInput] = @{ Target = $group; Error = $null }
                }
                catch {
                    if (Test-ToolkitNavigationException $_) { throw }
                    $resolvedGroups[$targetInput] = @{ Target = $null; Error = $_ }
                }
            }
            if ($resolvedGroups[$targetInput].Error) { throw $resolvedGroups[$targetInput].Error }
            $target = $resolvedGroups[$targetInput].Target
            $subject = Resolve-ExchangeCsvRecipient -Identity $subjectInput -AllowedRecipientTypes @('UserMailbox', 'MailUser', 'GuestMailUser', 'RemoteUserMailbox', 'MailUniversalDistributionGroup', 'MailUniversalSecurityGroup') -OperationLabel 'group membership'
            if (Test-ExchangeRecipientMatch -Left $target -Right $subject) {
                throw 'A group cannot be a member of itself.'
            }

            $pairKey = (Get-BulkRecipientKey -Recipient $target) + '|' + (Get-BulkRecipientKey -Recipient $subject)
            if ($seen.ContainsKey($pairKey)) {
                throw ("Duplicate or conflicting row for the same target and member. First occurrence was CSV row {0}." -f $seen[$pairKey])
            }
            $seen[$pairKey] = $rowNumber

            $present = Test-BulkMemberPresent -Snapshot (Get-BulkGroupMemberSnapshot -Group $target -Cache $memberCache) -Subject $subject
            $currentState = if ($present) { 'Present' } else { 'Absent' }
            $desiredPresent = ($action -eq 'Add')
            $plannedChange = if ($present -eq $desiredPresent) { 'NoChange' } else { $action }
        }
        catch {
            $status = 'Failed'
            $message = Get-ExceptionText -ErrorRecord $_
        }

        $preflight.Add([pscustomobject]@{
            RowNumber         = $rowNumber
            TargetDisplayName = if ($target) { $target.DisplayName } else { '' }
            TargetIdentity    = if ($target) { $target.Identity } else { $targetInput }
            TargetType        = if ($target) { $target.Type } else { '' }
            SubjectDisplayName = if ($subject) { $subject.DisplayName } else { '' }
            SubjectIdentity   = if ($subject) { $subject.Identity } else { $subjectInput }
            SubjectType       = if ($subject) { $subject.Type } else { '' }
            Action            = $action
            Permissions       = 'Member'
            AutoMapping       = ''
            CurrentState      = $currentState
            PlannedChange     = $plannedChange
            Status            = $status
            Message           = $message
            TargetObject      = $target
            SubjectObject     = $subject
        })
    }

    try {
        if (Test-BulkProposedGroupCycle -Rows $preflight -MemberCache $memberCache) {
            $cycleRow = @($preflight | Where-Object { $_.Status -eq 'Ready' -and $_.Action -eq 'Add' -and (Test-StaticMailEnabledGroupType -RecipientType $_.SubjectType) }) | Select-Object -First 1
            if ($cycleRow) {
                $cycleRow.Status = 'Failed'
                $cycleRow.Message = 'The combined existing and proposed nested-group relationships would contain a cycle.'
            }
        }
    }
    catch {
        $cycleRow = @($preflight | Where-Object { $_.Status -eq 'Ready' -and $_.Action -eq 'Add' -and (Test-StaticMailEnabledGroupType -RecipientType $_.SubjectType) }) | Select-Object -First 1
        if ($cycleRow) {
            $cycleRow.Status = 'Failed'
            $cycleRow.Message = 'Complete batch cycle validation failed: ' + (Get-ExceptionText -ErrorRecord $_)
        }
    }

    $authorityCache = $memberCache = $resolvedGroups = $null
    $preflightPath = Show-BulkExchangePreflight -Rows $preflight -Prefix 'ExchangeGroupMembers'
    if ($BulkPreviewOnly) {
        Write-Host "Preview only. No tenant changes were made. Review: $preflightPath"
        return
    }
    $failed = @($preflight | Where-Object { $_.Status -eq 'Failed' })
    if ($failed.Count -gt 0) {
        Write-Warning ("Preflight failed for {0} row(s). No Exchange changes were made. Correct the CSV and retry. Review: {1}" -f $failed.Count, $preflightPath)
        return
    }

    if (-not (Confirm-Action -Prompt ("Apply {0} validated group-member row(s)?" -f $preflight.Count) -Default 'No')) {
        Write-Host 'Bulk group-member import cancelled. No changes were made.' -ForegroundColor Yellow
        return
    }
    $stopOnFailure = Confirm-Action -Prompt 'Stop on the first execution failure?' -Default 'Yes'
    $batch = New-ToolkitBatch
    if (-not $batch) { return }
    $results = @(Invoke-BulkExchangeGroupApply -Batch $batch -Rows $preflight -Step 'Member' -StopOnFailure $stopOnFailure)
    Export-ToolkitBatch $batch
    $resultPath = Export-BulkExchangeRows -Rows $results -Prefix 'ExchangeGroupMembers-Results'
    $results | Format-Table -AutoSize -Wrap | Out-Host
    $results | Group-Object Result | Format-Table Name,Count -AutoSize | Out-Host
    Write-Host ("Bulk group-member processing finished. Results: {0}" -f $resultPath) -ForegroundColor Green
}
function Invoke-BulkExchangeGroupOwnerImport {
    $csvPath = Read-BulkCsvPath -Purpose 'Exchange group owner changes'
    if (-not $csvPath) { return }

    $rows = @(Import-Csv -LiteralPath $csvPath)
    Assert-BulkCsvColumns -Rows $rows -RequiredColumns @('TargetGroup', 'OwnerIdentity', 'Action') -ExpectedColumns 'TargetGroup,OwnerIdentity,Action'

    Write-Host ("Validating {0} group-owner row(s) before any writes..." -f $rows.Count) -ForegroundColor Cyan
    $preflight = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $ownerCache = @{}
    $rowNumber = 1
    foreach ($row in $rows) {
        $rowNumber++
        $targetInput = (ConvertTo-PlainString (Get-SafeProperty $row 'TargetGroup')).Trim()
        $subjectInput = (ConvertTo-PlainString (Get-SafeProperty $row 'OwnerIdentity')).Trim()
        $actionInput = (ConvertTo-PlainString (Get-SafeProperty $row 'Action')).Trim()
        $status = 'Ready'
        $message = ''
        $target = $null
        $subject = $null
        $action = $actionInput
        $currentState = 'Unknown'
        $plannedChange = ''
        $targetKey = ''

        try {
            $action = ConvertTo-BulkAction -Value $actionInput
            $target = Resolve-ExchangeCsvRecipient -Identity $targetInput -AllowedRecipientTypes @('MailUniversalDistributionGroup', 'MailUniversalSecurityGroup') -OperationLabel 'group-owner target' -AsTarget
            $subject = Resolve-ExchangeCsvRecipient -Identity $subjectInput -AllowedRecipientTypes @('UserMailbox', 'MailUser', 'GuestMailUser', 'RemoteUserMailbox') -OperationLabel 'group ownership'
            $targetKey = Get-BulkRecipientKey -Recipient $target
            $pairKey = $targetKey + '|' + (Get-BulkRecipientKey -Recipient $subject)
            if ($seen.ContainsKey($pairKey)) {
                throw ("Duplicate or conflicting row for the same target and owner. First occurrence was CSV row {0}." -f $seen[$pairKey])
            }
            $seen[$pairKey] = $rowNumber

            if (-not $ownerCache.ContainsKey($targetKey)) {
                $ownerCache[$targetKey] = @(Get-ExchangeGroupOwners -Target $target)
            }
            $present = Test-AssignmentState -Target $target -Subject $subject -Permission 'Owner'
            $currentState = if ($present) { 'Present' } else { 'Absent' }
            $desiredPresent = ($action -eq 'Add')
            $plannedChange = if ($present -eq $desiredPresent) { 'NoChange' } else { $action }
        }
        catch {
            $status = 'Failed'
            $message = Get-ExceptionText -ErrorRecord $_
        }

        $preflight.Add([pscustomobject]@{
            RowNumber         = $rowNumber
            TargetDisplayName = if ($target) { $target.DisplayName } else { '' }
            TargetIdentity    = if ($target) { $target.Identity } else { $targetInput }
            TargetType        = if ($target) { $target.Type } else { '' }
            SubjectDisplayName = if ($subject) { $subject.DisplayName } else { '' }
            SubjectIdentity   = if ($subject) { $subject.Identity } else { $subjectInput }
            SubjectType       = if ($subject) { $subject.Type } else { '' }
            Action            = $action
            Permissions       = 'Owner'
            AutoMapping       = ''
            CurrentState      = $currentState
            PlannedChange     = $plannedChange
            Status            = $status
            Message           = $message
            TargetKey         = $targetKey
            TargetObject      = $target
            SubjectObject     = $subject
        })
    }

    foreach ($targetKey in @($ownerCache.Keys)) {
        $projectedOwners = @{}
        foreach ($owner in @($ownerCache[$targetKey])) {
            $projectedOwners[(Get-BulkRecipientKey -Recipient $owner)] = $true
        }
        foreach ($item in @($preflight | Where-Object { $_.Status -eq 'Ready' -and $_.TargetKey -eq $targetKey -and $_.Action -eq 'Add' })) {
            $projectedOwners[(Get-BulkRecipientKey -Recipient $item.SubjectObject)] = $true
        }
        foreach ($item in @($preflight | Where-Object { $_.Status -eq 'Ready' -and $_.TargetKey -eq $targetKey -and $_.Action -eq 'Remove' })) {
            $projectedOwners.Remove((Get-BulkRecipientKey -Recipient $item.SubjectObject)) | Out-Null
        }
        if ($projectedOwners.Count -lt 1) {
            $blockedRow = @($preflight | Where-Object { $_.Status -eq 'Ready' -and $_.TargetKey -eq $targetKey -and $_.Action -eq 'Remove' }) | Select-Object -Last 1
            if ($blockedRow) {
                $blockedRow.Status = 'Failed'
                $blockedRow.Message = 'The combined CSV changes would leave this group without an owner.'
            }
        }
    }

    $preflightPath = Show-BulkExchangePreflight -Rows $preflight -Prefix 'ExchangeGroupOwners'
    if ($BulkPreviewOnly) {
        Write-Host "Preview only. No tenant changes were made. Review: $preflightPath"
        return
    }
    $failed = @($preflight | Where-Object { $_.Status -eq 'Failed' })
    if ($failed.Count -gt 0) {
        Write-Warning ("Preflight failed for {0} row(s). No Exchange changes were made. Correct the CSV and retry. Review: {1}" -f $failed.Count, $preflightPath)
        return
    }

    if (-not (Confirm-Action -Prompt ("Apply {0} validated group-owner row(s)?" -f $preflight.Count) -Default 'No')) {
        Write-Host 'Bulk group-owner import cancelled. No changes were made.' -ForegroundColor Yellow
        return
    }
    $stopOnFailure = Confirm-Action -Prompt 'Stop on the first execution failure?' -Default 'Yes'
    $batch = New-ToolkitBatch
    if (-not $batch) { return }

    # Additions run first so a batch that replaces the final owner remains valid.
    $executionRows = @($preflight | Sort-Object @{ Expression = { if ($_.Action -eq 'Add') { 0 } else { 1 } } }, RowNumber)
    $results = @(Invoke-BulkExchangeGroupApply -Batch $batch -Rows $executionRows -Step 'Owner' -StopOnFailure $stopOnFailure)
    Export-ToolkitBatch $batch
    $resultPath = Export-BulkExchangeRows -Rows ($results | Sort-Object RowNumber) -Prefix 'ExchangeGroupOwners-Results'
    $results | Sort-Object RowNumber | Format-Table -AutoSize -Wrap | Out-Host
    $results | Group-Object Result | Format-Table Name,Count -AutoSize | Out-Host
    Write-Host ("Bulk group-owner processing finished. Results: {0}" -f $resultPath) -ForegroundColor Green
}
function Invoke-BulkExchangeMailboxDelegateImport {
    $csvPath = Read-BulkCsvPath -Purpose 'Exchange mailbox delegate changes'
    if (-not $csvPath) { return }

    $rows = @(Import-Csv -LiteralPath $csvPath)
    Assert-BulkCsvColumns -Rows $rows -RequiredColumns @('TargetMailbox', 'UserIdentity', 'Action', 'FullAccess', 'SendAs', 'SendOnBehalf', 'AutoMapping') -ExpectedColumns 'TargetMailbox,UserIdentity,Action,FullAccess,SendAs,SendOnBehalf,AutoMapping'

    Write-Host ("Validating {0} mailbox-delegate row(s) before any writes..." -f $rows.Count) -ForegroundColor Cyan
    $preflight = New-Object System.Collections.Generic.List[object]
    $seen = @{}
    $rowNumber = 1
    foreach ($row in $rows) {
        $rowNumber++
        $targetInput = (ConvertTo-PlainString (Get-SafeProperty $row 'TargetMailbox')).Trim()
        $subjectInput = (ConvertTo-PlainString (Get-SafeProperty $row 'UserIdentity')).Trim()
        $actionInput = (ConvertTo-PlainString (Get-SafeProperty $row 'Action')).Trim()
        $status = 'Ready'
        $message = ''
        $target = $null
        $subject = $null
        $action = $actionInput
        $permissions = @()
        $currentStates = @()
        $plannedChanges = @()
        $autoMapping = $false

        try {
            $action = ConvertTo-BulkAction -Value $actionInput
            $fullAccess = ConvertTo-BulkBoolean -Value (Get-SafeProperty $row 'FullAccess') -ColumnName 'FullAccess'
            $sendAs = ConvertTo-BulkBoolean -Value (Get-SafeProperty $row 'SendAs') -ColumnName 'SendAs'
            $sendOnBehalf = ConvertTo-BulkBoolean -Value (Get-SafeProperty $row 'SendOnBehalf') -ColumnName 'SendOnBehalf'
            $autoMapping = ConvertTo-BulkBoolean -Value (Get-SafeProperty $row 'AutoMapping') -ColumnName 'AutoMapping' -DefaultValue $true -AllowBlank
            if (-not $fullAccess -and -not $sendAs -and -not $sendOnBehalf) {
                throw 'At least one of FullAccess, SendAs, or SendOnBehalf must be True.'
            }
            if ($fullAccess) { $permissions += 'FullAccess' }
            if ($sendAs) { $permissions += 'SendAs' }
            if ($sendOnBehalf) { $permissions += 'SendOnBehalf' }

            $target = Resolve-ExchangeCsvRecipient -Identity $targetInput -AllowedRecipientTypes @('UserMailbox', 'SharedMailbox') -OperationLabel 'mailbox-delegate target' -AsTarget
            $subject = Resolve-ExchangeCsvRecipient -Identity $subjectInput -AllowedRecipientTypes @('UserMailbox', 'MailUser', 'GuestMailUser', 'RemoteUserMailbox') -OperationLabel 'mailbox delegation'
            $pairKey = (Get-BulkRecipientKey -Recipient $target) + '|' + (Get-BulkRecipientKey -Recipient $subject)
            if ($seen.ContainsKey($pairKey)) {
                throw ("Duplicate or conflicting row for the same target and delegate. First occurrence was CSV row {0}." -f $seen[$pairKey])
            }
            $seen[$pairKey] = $rowNumber

            $desiredPresent = ($action -eq 'Add')
            $permissionStates = Get-TargetedMailboxPermissionStates -Target $target -Subject $subject -Permissions $permissions -StrictRead
            foreach ($permission in $permissions) {
                $present = [bool]$permissionStates[$permission]
                $currentStates += ('{0}={1}' -f $permission, $(if ($present) { 'Present' } else { 'Absent' }))
                if ($present -eq $desiredPresent) {
                    $plannedChanges += ($permission + '=NoChange')
                }
                else {
                    $plannedChanges += ($permission + '=' + $action)
                }
            }
        }
        catch {
            $status = 'Failed'
            $message = Get-ExceptionText -ErrorRecord $_
        }

        $preflight.Add([pscustomobject]@{
            RowNumber         = $rowNumber
            TargetDisplayName = if ($target) { $target.DisplayName } else { '' }
            TargetIdentity    = if ($target) { $target.Identity } else { $targetInput }
            TargetType        = if ($target) { $target.Type } else { '' }
            SubjectDisplayName = if ($subject) { $subject.DisplayName } else { '' }
            SubjectIdentity   = if ($subject) { $subject.Identity } else { $subjectInput }
            SubjectType       = if ($subject) { $subject.Type } else { '' }
            Action            = $action
            Permissions       = ($permissions -join ',')
            AutoMapping       = if ($action -eq 'Add' -and 'FullAccess' -in $permissions) { $autoMapping } else { 'NotApplicable' }
            CurrentState      = ($currentStates -join ';')
            PlannedChange     = ($plannedChanges -join ';')
            Status            = $status
            Message           = $message
            PermissionList    = @($permissions)
            AutoMappingValue  = $autoMapping
            TargetObject      = $target
            SubjectObject     = $subject
        })
    }

    $preflightPath = Show-BulkExchangePreflight -Rows $preflight -Prefix 'ExchangeMailboxDelegates'
    if ($BulkPreviewOnly) {
        Write-Host "Preview only. No tenant changes were made. Review: $preflightPath"
        return
    }
    $failed = @($preflight | Where-Object { $_.Status -eq 'Failed' })
    if ($failed.Count -gt 0) {
        Write-Warning ("Preflight failed for {0} row(s). No Exchange changes were made. Correct the CSV and retry. Review: {1}" -f $failed.Count, $preflightPath)
        return
    }

    if (-not (Confirm-Action -Prompt ("Apply {0} validated mailbox-delegate row(s)?" -f $preflight.Count) -Default 'No')) {
        Write-Host 'Bulk mailbox-delegate import cancelled. No changes were made.' -ForegroundColor Yellow
        return
    }
    $stopOnFailure = Confirm-Action -Prompt 'Stop on the first execution failure?' -Default 'Yes'
    $batch = New-ToolkitBatch
    if (-not $batch) { return }

    $results = New-Object System.Collections.Generic.List[object]
    $stopped = $false
    foreach ($item in $preflight) {
        $present = $item.Action -eq 'Add'
        $requested = if ($present) { 'Present' } else { 'Absent' }
        $action = if ($present) { 'GrantPermission' } else { 'RevokePermission' }
        if ($stopped) {
            $steps = @(foreach ($permission in $item.PermissionList) {
                New-ExchangeChangeOutcome $permission $null $requested $null $null 'NotAttempted' 'Stopped after a previous row.'
            })
        }
        else {
            $steps = @(Set-MailboxPermissionsSafe -Target $item.TargetObject -Subject $item.SubjectObject -Permissions @($item.PermissionList) `
                -Present $present -AutoMapping $item.AutoMappingValue -DeferAudit)
        }
        foreach ($step in $steps) {
            $extra = if ($step.Step -eq 'FullAccess' -and $present) { "RequestedAutoMapping=$($item.AutoMappingValue);AutoMappingVerified=False" }
            Add-ToolkitBatchStep -Batch $batch -RowNumber $item.RowNumber -Operation 'ExchangeMailboxDelegates' -Step $step.Step `
                -Target $item.TargetObject -Subject $item.SubjectObject -Outcome $step -AuditAction $action -Extra $extra
        }
        $rowOutcome = Get-ExchangeChangeAggregate -Steps $steps
        $messages = @($steps | ForEach-Object { '{0}: {1} {2}' -f $_.Step, $_.Result, (Protect-EvidenceError $_.Reason) })
        $results.Add([pscustomobject][ordered]@{
            RowNumber = $item.RowNumber; TargetMailbox = $item.TargetIdentity; UserIdentity = $item.SubjectIdentity
            Action = $item.Action; Permissions = $item.Permissions; AutoMapping = $item.AutoMapping
            Result = $rowOutcome.Result; Verified = $rowOutcome.Verified; Message = ($messages -join ' | ')
            BatchId = $batch.Id; CorrelationIds = $steps.CorrelationId -join ';'
        })
        if ($stopOnFailure -and @($steps | Where-Object { $_.Result -in @('Failed','VerificationFailed') }).Count) { $stopped = $true }
    }

    Export-ToolkitBatch $batch
    $resultPath = Export-BulkExchangeRows -Rows $results -Prefix 'ExchangeMailboxDelegates-Results'
    $results | Format-Table -AutoSize -Wrap | Out-Host
    $results | Group-Object Result | Format-Table Name,Count -AutoSize | Out-Host
    Write-Host ("Bulk mailbox-delegate processing finished. Results: {0}" -f $resultPath) -ForegroundColor Green
}
function Invoke-BulkExchangeOperationsMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'Bulk Exchange CSV operations' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Exchange groups'
        Write-Host '[1] Import group member changes from CSV'
        Write-Host '[2] Import group owner changes from CSV'
        Write-Host ''
        Write-Host 'Mailboxes'
        Write-Host '[3] Import mailbox delegate changes from CSV'
        Write-Host '[4] Recheck previous batch (read-only)'
        Write-Host ''
        Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Exchange Online administration'

        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Invoke-BulkExchangeGroupMemberImport }
                '2' { Invoke-BulkExchangeGroupOwnerImport }
                '3' { Invoke-BulkExchangeMailboxDelegateImport }
                '4' { Invoke-ToolkitBatchRecheckMenu }
                '0' { return }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default { Write-Warning 'Enter a number from 0 through 4.' }
            }
        }
        catch {
            Write-Host ("Bulk Exchange operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-CreateExchangeRecipientMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'Create Exchange recipient' -ForegroundColor Cyan
        Write-Host '[1] Create shared mailbox'
        Write-Host '[2] Create distribution group'
        Write-Host '[3] Create mail-enabled security group'
        Show-ToolkitNavigationOptions -Service Exchange -BackLabel 'Exchange Online administration'

        try {
            $target = $null
            $selectionIsValid = $true
            switch ((Read-Host 'Selection').Trim()) {
                '1' { $target = Invoke-CreateSharedMailboxWizard }
                '2' { $target = Invoke-CreateDistributionGroupWizard -GroupType Distribution }
                '3' { $target = Invoke-CreateDistributionGroupWizard -GroupType Security }
                '0' { return }
                '00' { Invoke-ToolkitNavigation -Destination ExchangeHome }
                default {
                    Write-Warning 'Enter 0, 1, 2, or 3.'
                    $selectionIsValid = $false
                }
            }
            if (-not $selectionIsValid) { continue }

            if (-not $target) {
                continue
            }

            Show-TargetSummary -Target $target
            $result = Invoke-TargetMenu -Target $target
            if ($result -eq 'Back') {
                Invoke-ExistingTargetSelection | Out-Null
            }
            return
        }
        catch {
            Write-Host ("Creation operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Invoke-ManualExchangeRecipientDirectoryRefresh {
    $oldCount = @($script:ExchangeRecipientDirectoryCache).Count
    $oldLoadedAt = $script:ExchangeRecipientDirectoryLoadedAtUtc
    $oldLoadedText = if ($oldLoadedAt) {
        $oldLoadedAt.ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz')
    }
    else {
        'Unknown'
    }
    $target = [pscustomobject]@{
        Type = 'ExchangeTenant'; DisplayName = 'Exchange recipient directory'
        Identity = $script:ExchangeTenantId; ObjectId = $script:ExchangeTenantId; SearchText = ''
    }

    Write-Host ''
    Write-Host 'Exchange recipient-directory refresh' -ForegroundColor Cyan
    Write-Host ''
    Write-Host ("Current records  : {0:N0}" -f $oldCount)
    Write-Host ("Currently loaded : {0}" -f $oldLoadedText)
    Write-Host ''
    Write-Host 'Read-only Exchange operation:' -ForegroundColor Cyan
    Write-Host 'Get-EXORecipient -ResultSize Unlimited' -ForegroundColor White
    Write-Host ''
    Write-Host 'The existing cache will remain available if the refresh fails.' -ForegroundColor Gray
    if (-not (Confirm-Action -Prompt 'Force refresh the Exchange recipient directory now?' -Default No)) {
        return
    }

    try {
        Reload-ExchangeRecipientDirectory | Out-Null
        $newCount = @($script:ExchangeRecipientDirectoryCache).Count
        $newLoadedAt = $script:ExchangeRecipientDirectoryLoadedAtUtc.ToLocalTime()
        Write-Host ("Previous cache : {0:N0} records; loaded {1}" -f $oldCount, $oldLoadedText) -ForegroundColor Gray
        Write-Host ("Current cache  : {0:N0} records; loaded {1}" -f $newCount, $newLoadedAt.ToString('yyyy-MM-dd HH:mm:ss zzz')) -ForegroundColor Green
        Write-AuditRecord -Action 'RefreshExchangeRecipientDirectory' -Target $target `
            -PreviousState ("Count={0};Loaded={1}" -f $oldCount, $oldLoadedText) `
            -RequestedState 'Live tenant refresh' -Result 'Success' -Verified $true `
            -Details ("ReadOnly=True;Cmdlet=Get-EXORecipient;NewCount={0};NewLoaded={1}" -f $newCount, $newLoadedAt.ToString('o'))
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        Write-AuditRecord -Action 'RefreshExchangeRecipientDirectory' -Target $target `
            -PreviousState ("Count={0};Loaded={1}" -f $oldCount, $oldLoadedText) `
            -RequestedState 'Live tenant refresh' -Result 'Failed' -Verified $false `
            -Details 'ReadOnly=True;Cmdlet=Get-EXORecipient;ExistingCachePreserved=True' -ErrorMessage $message
        throw
    }
}

function Invoke-ExchangeAdministrationMenu {
    $script:CurrentService = 'Exchange'
    while ($true) {
        Write-Host ''
        Write-Host 'Exchange Online administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Recipients'
        Write-Host '[1] Manage an Exchange recipient'
        Write-Host '[2] Create an Exchange recipient'
        Write-Host '[3] Bulk Exchange CSV operations'
        Write-Host ''
        Write-Host 'Diagnostics and reporting'
        Write-Host '[4] Message trace'
        Write-Host '[5] Mail-flow diagnostics'
        Write-Host '[6] Effective group recipients'
        Write-Host '[8] Investigate group delivery'
        Write-Host '[9] Room and equipment inspector'
        Write-Host ''
        Write-Host 'Cached service data'
        Write-Host '[7] Force refresh Exchange recipient directory'
        Write-Host ''
        Write-Host '[0] Exit'

        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Invoke-ExistingTargetSelection | Out-Null }
                '2' { Invoke-CreateExchangeRecipientMenu }
                '3' { Invoke-BulkExchangeOperationsMenu }
                '4' { Invoke-MessageTraceMenu }
                '5' { Invoke-MailFlowDiagnosticsMenu }
                '6' { Invoke-ExchangeGroupExpansionMenu }
                '7' { Invoke-ManualExchangeRecipientDirectoryRefresh }
                '8' { Invoke-ExchangeGroupDeliveryInvestigation }
                '9' { Invoke-ExchangeResourceInspector }
                '0' { return }
                '00' { continue }
                default { Write-Warning 'Enter a number from 0 through 9.' }
            }
        }
        catch {
            $destination = Get-ToolkitNavigationDestination -ErrorRecord $_
            if ($destination -eq 'ExchangeHome') { continue }
            Write-Host ("Exchange operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}

function Initialize-StandaloneExchangeDirectory {
    if ($Fresh -or $RefreshCache) {
        Reload-ExchangeRecipientDirectory | Out-Null
        return $true
    }
    $cache = Get-PersistentExchangeRecipientDirectoryCache
    $invalidReason = if ($null -eq $cache) {
        'it has not been loaded'
    }
    else {
        Get-ExchangeRecipientDirectoryCacheInvalidReason -Cache $cache
    }

    if ($invalidReason) {
        Write-Host ''
        Write-Host ("The Exchange recipient directory will be loaded automatically because {0}." -f $invalidReason) -ForegroundColor Yellow
        Reload-ExchangeRecipientDirectory | Out-Null
        return $true
    }

    $loadedAt = ConvertFrom-ExchangeRecipientCacheTimestamp -Cache $cache
    Write-Host ''
    Write-Host 'A cached Exchange recipient directory is available in this PowerShell window.' -ForegroundColor Cyan
    Write-Host ("Recipients : {0:N0}" -f @((Get-SafeProperty $cache 'Recipients' @())).Count)
    Write-Host ("Loaded     : {0}" -f $loadedAt.ToLocalTime())
    Write-Host ("Account    : {0}" -f (ConvertTo-PlainString (Get-SafeProperty $cache 'Administrator')))
    Write-Host ''
    Write-Host '[1] Continue with cached directory [default]'
    Write-Host '[2] Reload directory from Exchange'
    Write-Host '[0] Exit'
    while ($true) {
        $selection = (Read-Host 'Selection [1]').Trim()
        if (-not $selection) { $selection = '1' }
        switch ($selection) {
            '1' {
                Set-ExchangeRecipientDirectoryCacheSnapshot -Cache $cache
                Write-Host ("Recipient search is ready using {0:N0} cached mail-enabled recipients." -f @($script:ExchangeRecipientDirectoryCache).Count) -ForegroundColor Green
                return $true
            }
            '2' {
                Reload-ExchangeRecipientDirectory | Out-Null
                return $true
            }
            '0' { return $false }
            default { Write-Warning 'Enter 0, 1, or 2.' }
        }
    }
}

function Start-M365ExchangeAdmin {
    Initialize-OutputDirectories
    Write-Host ''
    Write-Host ("{0} v{1}" -f $script:ToolName, $script:ToolVersion) -ForegroundColor Cyan
    Write-Host 'Windows PowerShell 5.1 standalone Exchange Online edition'
    Write-Host ("Audit log: {0}" -f $script:AuditPath)
    Write-Host ''
    Write-Host 'Preparing Exchange Online administration...' -ForegroundColor Cyan
    if (-not (Initialize-ExchangeModule)) { return }
    Connect-ExchangeService
    if ($QuickLookup -and -not $RefreshCache) { Write-Host 'Quick lookup: full recipient directory deferred until a directory search or report needs it.' }
    elseif (-not (Initialize-StandaloneExchangeDirectory)) { return }
    Invoke-ExchangeAdministrationMenu
    Write-Host ''
    Write-Host ("Exchange Online session finished. Audit log: {0}" -f $script:AuditPath) -ForegroundColor Green
}

try {
    Start-M365ExchangeAdmin
}
catch {
    Write-Host ("Fatal Exchange Online error: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
    Write-Host ("Audit location: {0}" -f $script:AuditPath)
    exit 1
}
