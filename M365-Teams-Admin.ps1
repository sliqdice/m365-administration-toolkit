#Requires -Version 5.1

[CmdletBinding()]
param(
    [string]$OutputRoot = '',
    [ValidateRange(1, 5)]
    [int]$ReadRetryCount = 4,
    [ValidateRange(1, 3)]
    [int]$WriteAttemptCount = 2,
    [string]$VoicePolicyMapPath = '',
    [string[]]$ApprovedMeetingPolicies = @(),
    [string[]]$DeprecatedMeetingPolicies = @(),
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
    foreach ($setting in 'OutputRoot', 'VoicePolicyMapPath') {
        if ($PSBoundParameters.ContainsKey($setting) -or -not $settings.ContainsKey($setting)) { continue }
        $value = $settings[$setting]
        if ($value -isnot [string]) { throw "Profile setting '$setting' must be a string." }
        if ($value -and -not [IO.Path]::IsPathRooted($value)) {
            $value = Join-Path $profileFile.DirectoryName $value
        }
        Set-Variable -Name $setting -Value $value
    }
    foreach ($setting in 'ApprovedMeetingPolicies', 'DeprecatedMeetingPolicies') {
        if ($PSBoundParameters.ContainsKey($setting) -or -not $settings.ContainsKey($setting)) { continue }
        $values = @($settings[$setting])
        foreach ($value in $values) {
            if ($value -isnot [string] -or -not $value.Trim()) {
                throw "Profile setting '$setting' must contain only non-empty policy names."
            }
        }
        Set-Variable -Name $setting -Value ([string[]]$values)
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

$script:ToolVersion = '1.3.1'
$script:Administrator = 'Unknown'
$script:ConnectionContext = ''
$script:AuditDirectory = Join-Path $OutputRoot 'Audit'
$script:ExportDirectory = Join-Path $OutputRoot 'Exports'
$script:ReadRetryCount = $ReadRetryCount
$script:WriteAttemptCount = $WriteAttemptCount
$script:ToolkitSessionStateSchemaVersion = 1

$script:ToolName = 'M365 Microsoft Teams Administration'
$script:ToolkitSessionStateVariableName = 'M365TeamsAdminSessionStateV300'
$script:TeamsConnected = $false
$script:TeamsAvailable = $false
$script:TeamsStartupError = ''
$script:TeamsModuleChecked = $false
$script:TeamsModuleImportedThisRun = $false
$script:TeamsPolicyCache = $null
$script:TeamsPolicyCacheSchemaVersion = 2
$script:TeamsPolicyCacheVariableName = 'M365TeamsAdminPolicyCacheV300'
$script:TeamsUserDirectoryCache = $null
$script:TeamsUserDirectoryCacheSchemaVersion = 1
$script:TeamsUserDirectoryCacheVariableName = 'M365TeamsAdminUserDirectoryCacheV320'
$script:TeamsUserDirectory = $null
$script:TeamsUserIndexByUpn = @{}
$script:TeamsUserIndexByAlias = @{}
$script:TeamsUserIndexByObjectId = @{}
$script:TeamsUserIndexBySipAddress = @{}
$script:MaximumDisplayedTeamsUserCandidates = 20
$script:TeamsTenantId = ''
$script:CurrentService = 'Teams'
$script:TeamsVoicePolicyMap = @{}
$script:TeamsVoiceRouteTypes = @('Local', 'Mobile', 'International', 'National')
$script:TeamsPhoneNumberTypes = @('DirectRouting', 'CallingPlan', 'OperatorConnect')
$script:KnownTeamsMeetingPolicies = $ApprovedMeetingPolicies
$script:DeprecatedTeamsMeetingPolicies = $DeprecatedMeetingPolicies
$script:AuditPath = Join-Path $script:AuditDirectory ('M365-TeamsAdmin-Audit-v2-{0}.csv' -f (Get-Date -Format 'yyyyMMdd'))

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
            TeamsModuleVersion               = ''
TeamsCommandsValidatedVersion    = ''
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
        [ValidateSet('TeamsHome')]
        [string]$Destination
    )
    $exception = New-Object System.OperationCanceledException ("Toolkit navigation: {0}" -f $Destination)
    $exception.Data['M365NavigationDestination'] = $Destination
    return $exception
}
function Invoke-ToolkitNavigation {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('TeamsHome')]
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
        [ValidateSet('Teams')]
        [string]$Service,
        [string]$BackLabel = 'Back'
    )
    Write-Host ("[0] {0}" -f $BackLabel)
    Write-Host '[00] Microsoft Teams administration'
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
        TenantId             = if ($script:TeamsTenantId) { $script:TeamsTenantId } else { 'Unknown' }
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
function Confirm-Action {
    param(
        [Parameter(Mandatory = $true)][string]$Prompt,
        [Parameter(Mandatory = $true)][ValidateSet('Yes', 'No')][string]$Default
    )

    if ($script:ConnectionContext) { Write-Host $script:ConnectionContext -ForegroundColor Cyan }
    $suffix = if ($Default -eq 'Yes') { '[Y/n]' } else { '[y/N]' }
    while ($true) {
        $answer = (Read-Host ("{0} {1}" -f $Prompt, $suffix)).Trim()
        if ($answer -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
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
function Assert-TeamsCommands {
    $requiredCommands = @(
        'Connect-MicrosoftTeams',
        'Get-CsTenant',
        'Get-CsOnlineUser',
        'Get-CsTeamsMeetingPolicy',
        'Grant-CsTeamsMeetingPolicy',
        'Get-CsPhoneNumberAssignment',
        'Set-CsPhoneNumberAssignment',
        'Remove-CsPhoneNumberAssignment',
        'Get-CsTenantDialPlan',
        'Grant-CsTenantDialPlan',
        'Get-CsOnlineVoiceRoutingPolicy',
        'Grant-CsOnlineVoiceRoutingPolicy',
        'Get-CsTeamsSurvivableBranchAppliancePolicy',
        'Grant-CsTeamsSurvivableBranchAppliancePolicy'
    )
    $availableCommands = @(Get-Command -Name $requiredCommands -ErrorAction SilentlyContinue |
        ForEach-Object { $_.Name })
    $missingCommands = @($requiredCommands | Where-Object { $availableCommands -notcontains $_ })
    if ($missingCommands.Count -gt 0) {
        throw ("The installed MicrosoftTeams module does not provide required command(s): {0}. Update it in Windows PowerShell 5.1 with: Update-Module MicrosoftTeams" -f ($missingCommands -join ', '))
    }
}
function Initialize-TeamsModule {
    $state = Get-ToolkitSessionState
    $module = Get-Module -Name MicrosoftTeams |
        Sort-Object Version -Descending |
        Select-Object -First 1

    if (-not $module) {
        $availableModule = Get-Module -ListAvailable -Name MicrosoftTeams |
            Sort-Object Version -Descending |
            Select-Object -First 1
        if (-not $availableModule) {
            Write-Host 'MicrosoftTeams is not installed.'
            if (-not (Confirm-Action -Prompt 'Install MicrosoftTeams for the current user and retry startup?' -Default No)) {
                Write-Host 'Installation declined. Exiting without connecting to Microsoft Teams.'
                return $null
            }
            Install-Module -Name MicrosoftTeams -Scope CurrentUser -ErrorAction Stop | Out-Null
            $availableModule = Get-Module -ListAvailable -Name MicrosoftTeams |
                Sort-Object Version -Descending |
                Select-Object -First 1
            if (-not $availableModule) {
                throw 'MicrosoftTeams is still unavailable after installation. Check the module path and restart Windows PowerShell.'
            }
        }

        Write-Host ("Loading MicrosoftTeams {0}..." -f $availableModule.Version) -ForegroundColor Cyan
        Import-Module -Name $availableModule.Path -Global -ErrorAction Stop
        $script:TeamsModuleImportedThisRun = $true
        $module = Get-Module -Name MicrosoftTeams |
            Sort-Object Version -Descending |
            Select-Object -First 1
    }
    else {
        Write-Host ("MicrosoftTeams {0} is already loaded." -f $module.Version) -ForegroundColor Green
    }

    if (-not $module) {
        throw 'MicrosoftTeams could not be loaded.'
    }

    $moduleVersion = $module.Version.ToString()
    if ((ConvertTo-PlainString (Get-SafeProperty $state 'TeamsCommandsValidatedVersion')) -ne $moduleVersion) {
        Assert-TeamsCommands
        $state.TeamsCommandsValidatedVersion = $moduleVersion
    }

    $state.TeamsModuleVersion = $moduleVersion
    Save-ToolkitSessionState -State $state
    $script:TeamsModuleChecked = $true
    $script:TeamsAvailable = $true
    return $module
}
function Resolve-TeamsConnectedAccount {
    try {
        # This is a module implementation detail, not a documented Teams cmdlet.
        # Read only account and tenant metadata, and fail closed if it changes.
        $provider = [Microsoft.TeamsCmdlets.Powershell.Connect.Models.AzureRmProfileProvider]::Instance
        $profile = Get-SafeProperty $provider 'Profile'
        $context = Get-SafeProperty $profile 'Context'
        $account = Get-SafeProperty $context 'Account'
        $accountId = ConvertTo-PlainString (Get-SafeProperty $account 'Id')
        $tenantId = (ConvertTo-PlainString (Get-SafeProperty $context 'TenantId')).Trim()
        if (-not $tenantId) {
            $tenant = Get-SafeProperty $context 'Tenant'
            $tenantId = (ConvertTo-PlainString (Get-SafeProperty $tenant 'Id')).Trim()
        }
        if (-not $tenantId -or $tenantId -ine $script:TeamsTenantId) {
            return ''
        }
        return $accountId.Trim()
    }
    catch {
        return ''
    }
}
function Connect-TeamsService {
    if ($script:TeamsConnected) {
        return $true
    }

    if (-not $script:TeamsAvailable) {
        Initialize-TeamsModule | Out-Null
    }
    if (-not $script:TeamsAvailable) {
        return $false
    }

    $connected = $false
    if (Get-Command -Name Get-CsTenant -ErrorAction SilentlyContinue) {
        try {
            Write-Host 'Validating an existing Microsoft Teams connection...' -ForegroundColor Cyan
            Get-CsTenant -ErrorAction Stop | Select-Object -First 1 | Out-Null
            $connected = $true
            Write-Host 'Reusing the existing Microsoft Teams connection.' -ForegroundColor Green
        }
        catch {
            if (Test-TransientError -ErrorRecord $_) {
                throw ("The existing Microsoft Teams connection could not be validated because of a temporary service or network error. Authentication was not restarted. Details: {0}" -f (Get-ExceptionText $_))
            }
            $connected = $false
        }
    }

    if (-not $connected) {
        Write-Host 'Connecting to Microsoft Teams...' -ForegroundColor Cyan
        $connection = Connect-MicrosoftTeams -ErrorAction Stop
        $account = Get-SafeProperty $connection 'Account'
        if ($account -isnot [string]) { $account = Get-SafeProperty $account 'Id' }
        if ($account -is [string] -and $account.Trim()) {
            $script:Administrator = $account.Trim()
        }
        Get-CsTenant -ErrorAction Stop | Select-Object -First 1 | Out-Null
        Write-Host 'Connected to Microsoft Teams.' -ForegroundColor Green
    }

    $script:TeamsConnected = $true
    $script:TeamsStartupError = ''
    return $true
}
function ConvertTo-TeamsPolicyName {
    param($Policy)

    if ($null -eq $Policy) {
        return ''
    }

    $identity = ConvertTo-PlainString (Get-SafeProperty -InputObject $Policy -Name 'Identity')
    if ([string]::IsNullOrWhiteSpace($identity)) {
        $identity = ConvertTo-PlainString $Policy
    }

    if ($identity -match '^(?i:Tag:)(.+)$') {
        return $Matches[1]
    }
    return $identity
}
function Get-TeamsMeetingPolicyClassification {
    param([Parameter(Mandatory = $true)][string]$PolicyName)

    if ($script:DeprecatedTeamsMeetingPolicies -contains $PolicyName) {
        return 'Deprecated / do not assign'
    }
    if ($script:KnownTeamsMeetingPolicies -contains $PolicyName) {
        return 'Approved tenant policy'
    }
    return 'Unclassified live policy'
}
function Save-TeamsPolicyDirectoryCache {
    param([Parameter(Mandatory = $true)]$Cache)

    $script:TeamsPolicyCache = $Cache
    Set-Variable -Scope Global -Name $script:TeamsPolicyCacheVariableName -Value $Cache -Force
}
function Get-PersistentTeamsPolicyDirectoryCache {
    if ($Fresh -or $RefreshCache -or $script:Administrator -eq 'Unknown') { return $null }
    $variable = Get-Variable -Scope Global -Name $script:TeamsPolicyCacheVariableName -ErrorAction SilentlyContinue
    if ($variable) {
        return $variable.Value
    }
    return $null
}
function Test-TeamsPolicyDirectoryCache {
    param($Cache)

    return [string]::IsNullOrWhiteSpace((Get-TeamsPolicyDirectoryCacheInvalidReason -Cache $Cache))
}
function Get-TeamsPolicyDirectoryCacheInvalidReason {
    param($Cache)

    if ($null -eq $Cache) {
        return 'it has not been loaded'
    }
    if ((Get-SafeProperty $Cache 'SchemaVersion' 0) -ne $script:TeamsPolicyCacheSchemaVersion) {
        return 'its cache format is not compatible with this script version'
    }

    $loadedAtText = ConvertTo-PlainString (Get-SafeProperty $Cache 'LoadedAtUtc')
    $loadedAt = [datetime]::MinValue
    if ([string]::IsNullOrWhiteSpace($loadedAtText) -or
        -not [datetime]::TryParse(
            $loadedAtText,
            [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::RoundtripKind,
            [ref]$loadedAt
        )) {
        return 'it does not contain a valid load timestamp'
    }

    $cachedTenant = ConvertTo-PlainString (Get-SafeProperty $Cache 'TenantId')
    if ($script:TeamsTenantId) {
        if (-not $cachedTenant) {
            return 'it does not contain the current Microsoft 365 tenant identity'
        }
        if ($cachedTenant -ine $script:TeamsTenantId) {
            return 'it belongs to a different Microsoft 365 tenant'
        }
    }

    $cachedAccount = ConvertTo-PlainString (Get-SafeProperty $Cache 'Account')
    if ($script:Administrator -and $script:Administrator -ne 'Unknown') {
        if (-not $cachedAccount) {
            return 'it does not contain the current administrator identity'
        }
        if ($cachedAccount -ine $script:Administrator) {
            return 'it was loaded using a different administrator account'
        }
    }

    foreach ($propertyName in @('MeetingPolicies', 'TenantDialPlans', 'VoiceRoutingPolicies', 'SbaPolicies')) {
        $property = $Cache.PSObject.Properties[$propertyName]
        if ($null -eq $property -or $null -eq $property.Value) {
            return ("it does not contain the expected {0} data" -f $propertyName)
        }
    }
    return ''
}
function New-TeamsPolicyDirectoryCacheSnapshot {
    Write-Host ''
    Write-Host 'Loading the live Microsoft Teams policy directory...' -ForegroundColor Cyan
    Write-Host 'Reading meeting, tenant dial-plan, voice-routing, and SBA policies from the tenant.'

    $meetingPolicies = @(Invoke-ReadWithRetry -Operation 'Teams meeting-policy directory read' -ScriptBlock {
        Get-CsTeamsMeetingPolicy -ErrorAction Stop
    })
    $tenantDialPlans = @(Invoke-ReadWithRetry -Operation 'Teams tenant dial-plan directory read' -ScriptBlock {
        Get-CsTenantDialPlan -ErrorAction Stop
    })
    $voiceRoutingPolicies = @(Invoke-ReadWithRetry -Operation 'Teams voice-routing policy directory read' -ScriptBlock {
        Get-CsOnlineVoiceRoutingPolicy -ErrorAction Stop
    })
    $sbaPolicies = @(Invoke-ReadWithRetry -Operation 'Teams SBA policy directory read' -ScriptBlock {
        Get-CsTeamsSurvivableBranchAppliancePolicy -ErrorAction Stop
    })

    $cache = [pscustomobject]@{
        SchemaVersion        = $script:TeamsPolicyCacheSchemaVersion
        LoadedAtUtc          = [DateTime]::UtcNow.ToString('o')
        Account              = $script:Administrator
        TenantId             = $script:TeamsTenantId
        MeetingPolicies      = @($meetingPolicies)
        TenantDialPlans      = @($tenantDialPlans)
        VoiceRoutingPolicies = @($voiceRoutingPolicies)
        SbaPolicies          = @($sbaPolicies)
    }
    if (-not (Test-TeamsPolicyDirectoryCache $cache)) {
        throw 'The newly loaded Microsoft Teams policy directory failed validation.'
    }
    return $cache
}
function Write-TeamsPolicyDirectoryReadySummary {
    param([Parameter(Mandatory = $true)]$Cache)

    $meetingPolicies = @((Get-SafeProperty $Cache 'MeetingPolicies'))
    $tenantDialPlans = @((Get-SafeProperty $Cache 'TenantDialPlans'))
    $voiceRoutingPolicies = @((Get-SafeProperty $Cache 'VoiceRoutingPolicies'))
    $sbaPolicies = @((Get-SafeProperty $Cache 'SbaPolicies'))
    Write-Host 'Teams policy directory is ready.' -ForegroundColor Green
    Write-Host ("Meeting policies      : {0}" -f $meetingPolicies.Count)
    Write-Host ("Tenant dial plans      : {0}" -f $tenantDialPlans.Count)
    Write-Host ("Voice routing policies : {0}" -f $voiceRoutingPolicies.Count)
    Write-Host ("SBA policies           : {0}" -f $sbaPolicies.Count)
    Write-Host 'This directory will remain cached while this PowerShell window stays open.'
}
function Reload-TeamsPolicyDirectory {
    $cache = New-TeamsPolicyDirectoryCacheSnapshot
    Save-TeamsPolicyDirectoryCache -Cache $cache
    Write-TeamsPolicyDirectoryReadySummary -Cache $cache
    return $cache
}
function Initialize-TeamsPolicyDirectory {
    if ($script:TeamsPolicyCache -and (Test-TeamsPolicyDirectoryCache $script:TeamsPolicyCache)) {
        return $true
    }

    $cache = Get-PersistentTeamsPolicyDirectoryCache
    if (Test-TeamsPolicyDirectoryCache $cache) {
        $loadedAt = [DateTime]::Parse(
            (ConvertTo-PlainString (Get-SafeProperty $cache 'LoadedAtUtc')),
            [System.Globalization.CultureInfo]::InvariantCulture,
            [System.Globalization.DateTimeStyles]::RoundtripKind
        ).ToLocalTime()

        $script:TeamsPolicyCache = $cache
        Write-Host ("Using the cached Microsoft Teams policy directory loaded at {0}." -f $loadedAt) -ForegroundColor Green
        Write-Host ("Meeting={0}; DialPlans={1}; VoiceRouting={2}; SBA={3}" -f
            @((Get-SafeProperty $cache 'MeetingPolicies')).Count,
            @((Get-SafeProperty $cache 'TenantDialPlans')).Count,
            @((Get-SafeProperty $cache 'VoiceRoutingPolicies')).Count,
            @((Get-SafeProperty $cache 'SbaPolicies')).Count)
        Write-Host 'Use the tenant Teams policy directory menu to refresh this service cache.' -ForegroundColor Gray
        return $true
    }

    if ($QuickLookup -and -not (Confirm-Action -Prompt 'Load the Teams policy directory for this action?' -Default No)) { return $false }
    Reload-TeamsPolicyDirectory | Out-Null
    return $true
}
function Show-TeamsPolicyDirectory {
    if (-not (Initialize-TeamsPolicyDirectory)) { return }
    $cache = $script:TeamsPolicyCache
    Write-Host ''
    Write-Host 'Current Microsoft Teams policy directory' -ForegroundColor Cyan
    Write-Host ("Loaded: {0}" -f ([DateTime]::Parse((ConvertTo-PlainString (Get-SafeProperty $cache 'LoadedAtUtc'))).ToLocalTime()))

    Write-Host ''
    Write-Host 'Meeting policies' -ForegroundColor Cyan
    @((Get-SafeProperty $cache 'MeetingPolicies')) |
        ForEach-Object {
            $name = ConvertTo-TeamsPolicyName $_
            [pscustomobject]@{
                Policy         = $name
                Classification = Get-TeamsMeetingPolicyClassification -PolicyName $name
            }
        } |
        Sort-Object Policy |
        Format-Table -AutoSize |
        Out-Host

    Write-Host 'Tenant dial plans' -ForegroundColor Cyan
    @((Get-SafeProperty $cache 'TenantDialPlans')) |
        ForEach-Object { [pscustomobject]@{ Policy = ConvertTo-TeamsPolicyName $_ } } |
        Sort-Object Policy |
        Format-Table -AutoSize |
        Out-Host

    Write-Host 'Online voice routing policies' -ForegroundColor Cyan
    @((Get-SafeProperty $cache 'VoiceRoutingPolicies')) |
        ForEach-Object { [pscustomobject]@{ Policy = ConvertTo-TeamsPolicyName $_ } } |
        Sort-Object Policy |
        Format-Table -AutoSize |
        Out-Host

    Write-Host 'SBA policies' -ForegroundColor Cyan
    @((Get-SafeProperty $cache 'SbaPolicies')) |
        ForEach-Object { [pscustomobject]@{ Policy = ConvertTo-TeamsPolicyName $_ } } |
        Sort-Object Policy |
        Format-Table -AutoSize |
        Out-Host
}
function Get-TeamsOnlineUserObjectId {
    param([AllowNull()]$User)

    $objectId = ConvertTo-PlainString (Get-SafeProperty $User 'ObjectId')
    if (-not $objectId) {
        $objectId = ConvertTo-PlainString (Get-SafeProperty $User 'Identity')
    }
    return $objectId
}
function Get-TeamsUserDirectoryCacheInvalidReason {
    param($Cache)

    if ($null -eq $Cache) {
        return 'it has not been loaded'
    }
    if ((Get-SafeProperty $Cache 'SchemaVersion' 0) -ne $script:TeamsUserDirectoryCacheSchemaVersion) {
        return 'its cache format is not compatible with this script version'
    }

    $loadedAtText = ConvertTo-PlainString (Get-SafeProperty $Cache 'LoadedAtUtc')
    $loadedAt = [datetime]::MinValue
    if ([string]::IsNullOrWhiteSpace($loadedAtText) -or
        -not [datetime]::TryParse(
            $loadedAtText,
            [Globalization.CultureInfo]::InvariantCulture,
            [Globalization.DateTimeStyles]::RoundtripKind,
            [ref]$loadedAt
        )) {
        return 'it does not contain a valid load timestamp'
    }

    $cachedTenant = ConvertTo-PlainString (Get-SafeProperty $Cache 'TenantId')
    if ($script:TeamsTenantId) {
        if (-not $cachedTenant) {
            return 'it does not contain the current Microsoft 365 tenant identity'
        }
        if ($cachedTenant -ine $script:TeamsTenantId) {
            return 'it belongs to a different Microsoft 365 tenant'
        }
    }

    $cachedAccount = ConvertTo-PlainString (Get-SafeProperty $Cache 'Account')
    if ($script:Administrator -and $script:Administrator -ne 'Unknown') {
        if (-not $cachedAccount) {
            return 'it does not contain the current administrator identity'
        }
        if ($cachedAccount -ine $script:Administrator) {
            return 'it was loaded using a different administrator account'
        }
    }

    $users = @((Get-SafeProperty -InputObject $Cache -Name 'Users' -DefaultValue @()))
    if ($users.Count -eq 0) {
        return 'it does not contain any Microsoft Teams users'
    }
    return ''
}
function Test-TeamsUserDirectoryCache {
    param($Cache)

    return [string]::IsNullOrWhiteSpace((Get-TeamsUserDirectoryCacheInvalidReason -Cache $Cache))
}
function Get-PersistentTeamsUserDirectoryCache {
    if ($Fresh -or $RefreshCache -or $script:Administrator -eq 'Unknown') { return $null }
    $variable = Get-Variable -Scope Global -Name $script:TeamsUserDirectoryCacheVariableName -ErrorAction SilentlyContinue
    if ($variable) {
        return $variable.Value
    }
    return $null
}
function Initialize-TeamsUserDirectoryIndexes {
    param([Parameter(Mandatory = $true)][object[]]$Users)

    $script:TeamsUserIndexByUpn = @{}
    $script:TeamsUserIndexByAlias = @{}
    $script:TeamsUserIndexByObjectId = @{}
    $script:TeamsUserIndexBySipAddress = @{}

    foreach ($user in $Users) {
        $upn = (ConvertTo-PlainString (Get-SafeProperty $user 'UserPrincipalName')).Trim()
        $alias = (ConvertTo-PlainString (Get-SafeProperty $user 'Alias')).Trim()
        $objectId = (Get-TeamsOnlineUserObjectId -User $user).Trim()
        $sipAddress = (ConvertTo-PlainString (Get-SafeProperty $user 'SipAddress')).Trim()
        if ($sipAddress -match '^(?i:sip:)(.+)$') { $sipAddress = $Matches[1] }

        if ($upn -and -not $script:TeamsUserIndexByUpn.ContainsKey($upn.ToLowerInvariant())) {
            $script:TeamsUserIndexByUpn[$upn.ToLowerInvariant()] = $user
        }
        if ($alias) {
            $key = $alias.ToLowerInvariant()
            if ($script:TeamsUserIndexByAlias.ContainsKey($key)) { $script:TeamsUserIndexByAlias[$key] = $null }
            else { $script:TeamsUserIndexByAlias[$key] = $user }
        }
        if ($objectId -and -not $script:TeamsUserIndexByObjectId.ContainsKey($objectId.ToLowerInvariant())) {
            $script:TeamsUserIndexByObjectId[$objectId.ToLowerInvariant()] = $user
        }
        if ($sipAddress) {
            $key = $sipAddress.ToLowerInvariant()
            if ($script:TeamsUserIndexBySipAddress.ContainsKey($key)) { $script:TeamsUserIndexBySipAddress[$key] = $null }
            else { $script:TeamsUserIndexBySipAddress[$key] = $user }
        }
    }
}
function Use-TeamsUserDirectoryCache {
    param([Parameter(Mandatory = $true)]$Cache)

    $script:TeamsUserDirectoryCache = $Cache
    $script:TeamsUserDirectory = @((Get-SafeProperty -InputObject $Cache -Name 'Users' -DefaultValue @()))
    Initialize-TeamsUserDirectoryIndexes -Users $script:TeamsUserDirectory
}
function Save-TeamsUserDirectoryCache {
    param([Parameter(Mandatory = $true)]$Cache)

    Use-TeamsUserDirectoryCache -Cache $Cache
    Set-Variable -Scope Global -Name $script:TeamsUserDirectoryCacheVariableName -Value $Cache -Force
}
function New-TeamsUserDirectoryCacheSnapshot {
    Write-Host ''
    Write-Host 'Loading the live Microsoft Teams user directory...' -ForegroundColor Cyan
    Write-Host 'Reading searchable user identity data from the tenant.'

    $users = @(Invoke-ReadWithRetry -Operation 'Teams searchable user-directory read' -ScriptBlock {
        Get-CompleteTeamsUserDirectory -Properties 'SipAddress' -SkipUserPolicies
    } | Where-Object { $null -ne $_ })
    if ($users.Count -eq 0) {
        throw 'The Microsoft Teams user directory returned no users.'
    }
    if (@($users | Where-Object { -not (Get-SafeProperty $_ 'UserPrincipalName') }).Count) {
        throw 'The user directory returned an incomplete identity projection. No cache was saved.'
    }

    $cache = [pscustomobject]@{
        SchemaVersion = $script:TeamsUserDirectoryCacheSchemaVersion
        LoadedAtUtc   = [DateTime]::UtcNow.ToString('o')
        Account       = $script:Administrator
        TenantId      = $script:TeamsTenantId
        Users         = @($users)
    }
    if (-not (Test-TeamsUserDirectoryCache $cache)) {
        throw 'The newly loaded Microsoft Teams user directory failed validation.'
    }
    return $cache
}
function Write-TeamsUserDirectoryReadySummary {
    param([Parameter(Mandatory = $true)]$Cache)

    $users = @((Get-SafeProperty -InputObject $Cache -Name 'Users' -DefaultValue @()))
    Write-Host 'Teams user directory is ready.' -ForegroundColor Green
    Write-Host ("Users                 : {0:N0}" -f $users.Count)
    Write-Host 'This directory will remain cached while this PowerShell window stays open.'
}
function Reload-TeamsUserDirectory {
    $cache = New-TeamsUserDirectoryCacheSnapshot
    Save-TeamsUserDirectoryCache -Cache $cache
    Write-TeamsUserDirectoryReadySummary -Cache $cache
    return $cache
}
function Ensure-TeamsUserDirectory {
    if ($script:TeamsUserDirectory -and @($script:TeamsUserDirectory).Count -gt 0) {
        return $true
    }

    $cache = Get-PersistentTeamsUserDirectoryCache
    if (Test-TeamsUserDirectoryCache $cache) {
        Save-TeamsUserDirectoryCache -Cache $cache
        return $true
    }

    if ($QuickLookup -and -not (Confirm-Action -Prompt 'Load the Teams user directory to search by name or alias?' -Default No)) { return $false }
    Reload-TeamsUserDirectory | Out-Null
    return $true
}
function Get-CachedExactTeamsUser {
    param([Parameter(Mandatory = $true)][string]$SearchText)

    if (-not $script:TeamsUserDirectory -or @($script:TeamsUserDirectory).Count -eq 0) {
        return $null
    }

    $query = $SearchText.Trim()
    $normalized = $query.ToLowerInvariant()
    $sipNormalized = $normalized
    if ($sipNormalized -match '^sip:(.+)$') { $sipNormalized = $Matches[1] }

    if ($script:TeamsUserIndexByUpn.ContainsKey($normalized)) { return $script:TeamsUserIndexByUpn[$normalized] }
    if ($script:TeamsUserIndexByAlias.ContainsKey($normalized)) { return $script:TeamsUserIndexByAlias[$normalized] }
    if ($script:TeamsUserIndexByObjectId.ContainsKey($normalized)) { return $script:TeamsUserIndexByObjectId[$normalized] }
    if ($script:TeamsUserIndexBySipAddress.ContainsKey($sipNormalized)) { return $script:TeamsUserIndexBySipAddress[$sipNormalized] }
    return $null
}
function Resolve-TeamsUser {
    param([Parameter(Mandatory = $true)][string]$SearchText)

    $query = $SearchText.Trim()
    $parsedObjectId = [guid]::Empty
    $isExactIdentityInput = (
        $query -match '^(?i:(?:sip:)?[^@\s]+@[^@\s]+)$' -or
        [guid]::TryParse($query, [ref]$parsedObjectId)
    )

    # Use the initialized in-memory directory first. If startup could not
    # initialize the directory, exact UPN/SIP/GUID operations still remain
    # available through one targeted live lookup instead of forcing a full
    # tenant-wide user read.
    if (-not ($QuickLookup -and $isExactIdentityInput) -and $script:TeamsUserDirectory -and @($script:TeamsUserDirectory).Count -gt 0) {
        $cachedExactUser = Get-CachedExactTeamsUser -SearchText $query
        if ($cachedExactUser) {
            return (New-TeamsTargetFromOnlineUser -User $cachedExactUser -RequestedIdentity $SearchText)
        }
    }

    # A full Get-CsOnlineUser directory can omit edge-case identities in some
    # service states. For syntactically exact UPN/SIP/GUID input, perform one
    # targeted live lookup before reporting that the identity does not exist.
    if ($isExactIdentityInput) {
        try {
            $exactUsers = @(Invoke-ReadWithRetry -Operation ("Exact Teams user lookup for {0}" -f $query) -MaximumAttempts 2 -ScriptBlock {
                Get-CsOnlineUser -Identity $query -ErrorAction Stop
            } | Where-Object { $null -ne $_ })
            if ($exactUsers.Count -eq 1 -and (Get-SafeProperty $exactUsers[0] 'UserPrincipalName')) {
                return (New-TeamsTargetFromOnlineUser -User $exactUsers[0] -RequestedIdentity $SearchText)
            }
            if ($exactUsers.Count -gt 1) { Write-Warning 'The exact lookup returned multiple users. Use a unique object ID or explicitly search by name.'; return $null }
        }
        catch {
            if (Test-TransientError -ErrorRecord $_) { throw }
            $errorText = Get-ExceptionText $_
            $isNotFoundError = $errorText -match '(?i)(not found|cannot be found|could not be found|does not exist|no (?:matching )?(?:Microsoft Teams |Teams )?user)'
            if (-not $isNotFoundError) { throw }
        }
        Write-Warning ("No Microsoft Teams user was found for the exact identity '{0}'. Enter a name or alias to explicitly search the directory." -f $SearchText)
        return $null
    }

    # Partial display-name/alias searches depend on the searchable directory.
    # Startup normally initializes it; this retry path is only for a previous
    # startup load failure or an invalidated cache.
    if (-not (Ensure-TeamsUserDirectory)) { return $null }

    $cachedExactUser = Get-CachedExactTeamsUser -SearchText $query
    if ($cachedExactUser) {
        return (New-TeamsTargetFromOnlineUser -User $cachedExactUser -RequestedIdentity $SearchText)
    }

    $needle = $query.ToLowerInvariant()
    $matches = @(
        $script:TeamsUserDirectory |
            ForEach-Object {
                $user = $_
                $displayName = ConvertTo-PlainString (Get-SafeProperty $user 'DisplayName')
                $upn = ConvertTo-PlainString (Get-SafeProperty $user 'UserPrincipalName')
                $alias = ConvertTo-PlainString (Get-SafeProperty $user 'Alias')
                $objectId = Get-TeamsOnlineUserObjectId -User $user
                $sipAddress = ConvertTo-PlainString (Get-SafeProperty $user 'SipAddress')
                $values = @($displayName, $upn, $alias, $objectId, $sipAddress)
                if (@($values | Where-Object { $_ -and $_.ToLowerInvariant().Contains($needle) }).Count -eq 0) {
                    return
                }
                $score = 0
                if ($upn -ieq $query -or $alias -ieq $query -or $objectId -ieq $query -or $sipAddress -ieq $query) { $score += 10000 }
                if ($displayName -ieq $query) { $score += 9000 }
                if ($upn -like ("{0}*" -f $query) -or $alias -like ("{0}*" -f $query)) { $score += 3000 }
                if ($displayName -like ("{0}*" -f $query)) { $score += 2500 }
                [pscustomobject]@{
                    User        = $user
                    Score       = $score
                    DisplayName = $displayName
                    UPN         = $upn
                }
            } |
            Sort-Object Score, DisplayName, UPN |
            Select-Object -Last $script:MaximumDisplayedTeamsUserCandidates
    )

    if ($matches.Count -eq 0) {
        Write-Warning ("No Microsoft Teams user matched '{0}' in the cached user directory." -f $SearchText)
        return $null
    }
    if ($matches.Count -eq 1) {
        return (New-TeamsTargetFromOnlineUser -User $matches[0].User -RequestedIdentity $SearchText)
    }

    Write-Host ''
    Write-Host ("Teams users matching '{0}'" -f $SearchText) -ForegroundColor Cyan
    for ($index = 0; $index -lt $matches.Count; $index++) {
        $candidate = $matches[$index]
        Write-Host ("[{0}] {1}" -f ($index + 1), $candidate.DisplayName)
        Write-Host ("    UPN      : {0}" -f $candidate.UPN)
    }
    Write-Host 'The closest matches are at the bottom of the list.' -ForegroundColor Gray
    Write-Host '[R] Refine the search'
    Write-Host '[0] Cancel'
    while ($true) {
        $selectionText = (Read-Host 'Select Teams user').Trim()
        if ($selectionText -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
        if ($selectionText -eq '0') { return $null }
        if ($selectionText -match '^(?i:R)$') { return $null }
        $selection = 0
        if ([int]::TryParse($selectionText, [ref]$selection) -and
            $selection -ge 1 -and $selection -le $matches.Count) {
            return (New-TeamsTargetFromOnlineUser -User $matches[$selection - 1].User -RequestedIdentity $SearchText)
        }
        Write-Warning ("Enter a number from 1 through {0}, R, or 0." -f $matches.Count)
    }
}
function Test-TeamsPhoneNumberSearchInput {
    param([Parameter(Mandatory = $true)][string]$SearchText)

    $value = $SearchText.Trim()
    return ($value -match '^(?i:tel:)?\+' -or $value -match '^(?i:phone:)')
}
function ConvertTo-TeamsPhoneNumberSearchValue {
    param([Parameter(Mandatory = $true)][string]$SearchText)

    $value = $SearchText.Trim()
    if ($value -match '^(?i:phone:)') {
        $value = $value.Substring(6).Trim()
    }
    if ($value -match '^(?i:tel:)') {
        $value = $value.Substring(4).Trim()
    }
    if ($value -match '^[1-9][0-9]{6,14}(;ext=[0-9]{1,10})?$') {
        $value = '+' + $value
    }
    if ($value -notmatch '^\+[1-9][0-9]{6,14}(;ext=[0-9]{1,10})?$') {
        throw 'Enter one exact Teams phone number in E.164 format, for example +12025550101 or +12025550101;ext=1234.'
    }
    return $value
}
function Resolve-TeamsUserByPhoneNumber {
    param([Parameter(Mandatory = $true)][string]$PhoneNumber)

    $assignments = @(Invoke-ReadWithRetry -Operation ("Teams phone-number lookup for {0}" -f $PhoneNumber) -ScriptBlock {
        @(Get-CsPhoneNumberAssignment -TelephoneNumber $PhoneNumber -ErrorAction Stop)
    } | Where-Object {
        $returnedNumber = (Get-TeamsPhoneAssignmentRecord $_).PhoneNumber
        $returnedNumber -and $returnedNumber.Equals($PhoneNumber, [System.StringComparison]::OrdinalIgnoreCase)
    })

    if ($assignments.Count -eq 0) {
        throw ("No Teams phone-number record was found for {0}." -f $PhoneNumber)
    }

    $assignedEntries = @($assignments | Where-Object {
        -not [string]::IsNullOrWhiteSpace((ConvertTo-PlainString (Get-SafeProperty $_ 'AssignedPstnTargetId')))
    })
    if ($assignedEntries.Count -eq 0) {
        $numberTypes = @($assignments | ForEach-Object {
            ConvertTo-PlainString (Get-SafeProperty $_ 'NumberType')
        } | Where-Object { $_ } | Select-Object -Unique)
        $typeText = if ($numberTypes.Count -gt 0) { ' Type: ' + ($numberTypes -join ', ') + '.' } else { '' }
        throw ("Teams contains {0}, but it is currently unassigned.{1}" -f $PhoneNumber, $typeText)
    }

    $targetMap = @{}
    foreach ($entry in $assignedEntries) {
        $targetId = (ConvertTo-PlainString (Get-SafeProperty $entry 'AssignedPstnTargetId')).Trim()
        if ($targetId) {
            $targetMap[$targetId.ToLowerInvariant()] = $targetId
        }
    }
    if ($targetMap.Count -ne 1) {
        throw ("Teams returned {0} different assigned targets for {1}. Review the number directly with Get-CsPhoneNumberAssignment before managing a user." -f $targetMap.Count, $PhoneNumber)
    }

    $assignedTargetId = @($targetMap.Values)[0]
    $selectedAssignment = @($assignedEntries | Where-Object {
        (ConvertTo-PlainString (Get-SafeProperty $_ 'AssignmentCategory')) -eq 'Primary'
    } | Select-Object -First 1)
    if ($selectedAssignment.Count -eq 0) {
        $selectedAssignment = @($assignedEntries | Select-Object -First 1)
    }
    $assignment = $selectedAssignment[0]
    $targetType = ConvertTo-PlainString (Get-SafeProperty $assignment 'TargetType')
    $capabilities = @(ConvertTo-StringList (Get-SafeProperty $assignment 'Capability'))
    $isUserAssignment = @($capabilities | Where-Object { $_ -eq 'UserAssignment' }).Count -gt 0
    $isVoiceApplicationAssignment = @($capabilities | Where-Object {
        $_ -in @('VoiceApplicationAssignment', 'ConferenceAssignment')
    }).Count -gt 0
    if ($targetType -match '(?i)(application|resource)' -or ($isVoiceApplicationAssignment -and -not $isUserAssignment)) {
        throw ("{0} is assigned to a Teams resource account or voice application ({1}), not a normal Teams user. Resource-account management is outside this user workflow." -f $PhoneNumber, $(if ($targetType) { $targetType } else { 'VoiceApplicationAssignment' }))
    }

    try {
        $users = @(Invoke-ReadWithRetry -Operation ("Teams user lookup for phone-number target {0}" -f $assignedTargetId) -ScriptBlock {
            Get-CsOnlineUser -Identity $assignedTargetId -ErrorAction Stop
        } | Where-Object { $null -ne $_ })
        if ($users.Count -ne 1 -or -not (Get-SafeProperty $users[0] 'UserPrincipalName')) { throw 'The exact phone target did not return one manageable user.' }
        $teamsUser = $users[0]
    }
    catch {
        throw ("{0} is assigned to target {1}, but Microsoft Teams did not return a manageable user. It may be a resource account or an unsupported target. Details: {2}" -f $PhoneNumber, $assignedTargetId, (Get-ExceptionText $_))
    }

    $target = New-TeamsTargetFromOnlineUser -User $teamsUser -RequestedIdentity $assignedTargetId
    $target.SearchText = $PhoneNumber
    $target | Add-Member -NotePropertyName MatchedPhoneNumber -NotePropertyValue $PhoneNumber -Force
    $target | Add-Member -NotePropertyName MatchedPhoneNumberType -NotePropertyValue (ConvertTo-PlainString (Get-SafeProperty $assignment 'NumberType')) -Force
    $target | Add-Member -NotePropertyName MatchedPhoneAssignmentCategory -NotePropertyValue (ConvertTo-PlainString (Get-SafeProperty $assignment 'AssignmentCategory')) -Force
    return $target
}
function Read-TeamsUser {
    while ($true) {
        $searchText = (Read-Host 'Teams user name, email address, UPN, alias, object ID, or exact phone number (0/00 for Teams menu)').Trim()
        if ($searchText -eq '0') { return $null }
        if ($searchText -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
        if (-not $searchText) {
            Write-Warning 'Enter a Teams user identity or 0 to return.'
            continue
        }

        try {
            if (Test-TeamsPhoneNumberSearchInput -SearchText $searchText) {
                $phoneNumber = ConvertTo-TeamsPhoneNumberSearchValue -SearchText $searchText
                Write-Host ("Searching Microsoft Teams for exact phone number {0}..." -f $phoneNumber) -ForegroundColor Cyan
                $target = Resolve-TeamsUserByPhoneNumber -PhoneNumber $phoneNumber
            }
            else {
                $target = Resolve-TeamsUser -SearchText $searchText
            }
            if ($target) {
                $matchedPhone = ConvertTo-PlainString (Get-SafeProperty $target 'MatchedPhoneNumber')
                if ($matchedPhone) {
                    $numberType = ConvertTo-PlainString (Get-SafeProperty $target 'MatchedPhoneNumberType')
                    $assignmentCategory = ConvertTo-PlainString (Get-SafeProperty $target 'MatchedPhoneAssignmentCategory')
                    Write-Host ("Resolved Teams phone number: {0} ({1}, {2})" -f $matchedPhone, $numberType, $assignmentCategory) -ForegroundColor Green
                    Write-Host ("Resolved Teams user: {0} <{1}>" -f $target.DisplayName, $target.Identity) -ForegroundColor Green
                }
                else {
                    Write-Host ("Resolved Teams user: {0} <{1}>" -f $target.DisplayName, $target.Identity) -ForegroundColor Green
                }
                return $target
            }
        }
        catch {
            Write-Host ("Teams user lookup failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Show-CurrentTeamsUserBanner {
    param([Parameter(Mandatory = $true)]$Target)

    Write-Host ''
    Write-Host ("Currently managing Teams user: {0} <{1}>" -f $Target.DisplayName, $Target.Identity) -ForegroundColor Cyan
}
function ConvertTo-TeamsPolicyAssignmentSummary {
    param(
        [string]$PolicyType,
        [AllowEmptyCollection()][object[]]$Assignments,
        [string]$ErrorText = ''
    )
    if ($ErrorText -or $Assignments.Count -gt 1 -or ($Assignments.Count -eq 1 -and -not (Get-SafeProperty $Assignments[0] 'PolicyName'))) {
        if (-not $ErrorText) { $ErrorText = 'Teams did not return one usable effective-policy record for this type.' }
        return [pscustomobject]@{
            PolicyType = $PolicyType; PolicyName = 'Unavailable'; Source = $ErrorText
            Status = 'Unavailable'; Reason = $ErrorText; SourceItems = @()
        }
    }
    # A successfully queried, supported policy type with no effective record means the
    # tenant or system default; an error or untyped projection does not.
    if (-not $Assignments.Count) {
        return [pscustomobject]@{ PolicyType = $PolicyType; PolicyName = 'Global'; Source = 'Tenant or system Global default'
            Status = 'Complete'; Reason = ''; SourceItems = @('Tenant or system Global default') }
    }
    $assignment = $Assignments[0]
    $policyName = ConvertTo-TeamsPolicyName (Get-SafeProperty $assignment 'PolicyName')
    $sources = @(foreach ($source in @(Get-SafeProperty $assignment 'PolicySource')) {
        $assignmentType = ConvertTo-PlainString (Get-SafeProperty $source 'AssignmentType')
        if (-not $assignmentType) { continue }
        $sourcePolicy = ConvertTo-TeamsPolicyName (Get-SafeProperty $source 'PolicyName')
        $reference = ConvertTo-PlainString (Get-SafeProperty $source 'Reference')
        $sourceText = $assignmentType
        if ($sourcePolicy) { $sourceText = '{0}: {1}' -f $sourceText, $sourcePolicy }
        if ($reference) { $sourceText = '{0} ({1})' -f $sourceText, $reference }
        $sourceText
    })
    return [pscustomobject]@{
        PolicyType = $PolicyType; PolicyName = $policyName; Source = if ($sources.Count) { $sources -join '; ' } else { 'Source not returned' }
        Status = if ($sources.Count) { 'Complete' } else { 'Partial' }; Reason = if (-not $sources.Count) { 'Teams did not expose the assignment source.' } else { '' }
        SourceItems = $sources
    }
}
function Get-TeamsPolicyAssignmentSummary {
    param([string]$Identity, [string]$PolicyType)
    try {
        $command = Get-Command Get-CsUserPolicyAssignment -ErrorAction SilentlyContinue
        if (-not $command -or -not $command.Parameters.ContainsKey('PolicyType')) { throw 'Filtered Get-CsUserPolicyAssignment is unavailable.' }
        $assignments = @(Invoke-ReadWithRetry -Operation "$PolicyType assignment read" -ScriptBlock {
            Get-CsUserPolicyAssignment -Identity $Identity -PolicyType $PolicyType -ErrorAction Stop
        } | Where-Object { $null -ne $_ })
        return (ConvertTo-TeamsPolicyAssignmentSummary $PolicyType $assignments)
    }
    catch { return (ConvertTo-TeamsPolicyAssignmentSummary $PolicyType @() (Protect-EvidenceError (Get-ExceptionText $_))) }
}
function Get-TeamsPolicyAssignmentIndex {
    param([string]$Identity,[string[]]$PolicyTypes)
    $index = @{}
    try {
        $command = Get-Command Get-CsUserPolicyAssignment -ErrorAction SilentlyContinue
        if (-not $command -or -not $command.Parameters.ContainsKey('Identity')) { throw 'Get-CsUserPolicyAssignment is not available.' }
        $unfiltered = @($command.ParameterSets | Where-Object {
            @($_.Parameters | Where-Object { $_.Name -eq 'Identity' }).Count -and
            -not @($_.Parameters | Where-Object { $_.Name -eq 'PolicyType' -and $_.IsMandatory }).Count
        }).Count -gt 0
        if (-not $unfiltered) {
            foreach ($type in $PolicyTypes) { $index[$type] = Get-TeamsPolicyAssignmentSummary -Identity $Identity -PolicyType $type }
            return $index
        }
        $rawIndex = @{}
        $assignments = @(Invoke-ReadWithRetry -Operation 'Read all policy assignments for one Teams user' -ScriptBlock {
            Get-CsUserPolicyAssignment -Identity $Identity -ErrorAction Stop
        } | Where-Object { $null -ne $_ })
        foreach ($record in $assignments) {
            $policyType = ConvertTo-PlainString (Get-SafeProperty $record 'PolicyType')
            if (-not $policyType) { throw 'The policy list returned a record without PolicyType; coverage cannot be established.' }
            if (-not $rawIndex.ContainsKey($policyType)) { $rawIndex[$policyType] = New-Object System.Collections.Generic.List[object] }
            $rawIndex[$policyType].Add($record)
        }
        foreach ($type in $PolicyTypes) {
            if ($rawIndex.ContainsKey($type)) { $index[$type] = ConvertTo-TeamsPolicyAssignmentSummary $type $rawIndex[$type].ToArray() }
            elseif ($type -ne 'TeamsMeetingPolicy') {
                $index[$type] = ConvertTo-TeamsPolicyAssignmentSummary $type @() 'Teams did not return effective evidence for this policy type in the all-policy read.'
            }
            else { $index[$type] = ConvertTo-TeamsPolicyAssignmentSummary $type @() }
        }
    }
    catch {
        $reason = Protect-EvidenceError (Get-ExceptionText $_)
        foreach ($type in $PolicyTypes) { $index[$type] = ConvertTo-TeamsPolicyAssignmentSummary $type @() $reason }
    }
    return $index
}
function Protect-EvidenceError {
    param([string]$Text)
    $clean = $Text -replace '(?i)\b(Bearer|Basic|Negotiate)\s+\S+', '$1 [redacted]' `
        -replace '(?i)(\b(?:access_token|refresh_token|id_token|client_secret|password|authorization|cookie|sig)\b["'']?\s*[:=]\s*)(?:"[^"]*"|''[^'']*''|[^\s,;&]+)', '$1[redacted]' `
        -replace '[\x00-\x1f\x7f]+', ' '
    return $clean.Substring(0, [Math]::Min($clean.Length, 500))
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
    if (-not (Test-ToolkitGuid $script:TeamsTenantId)) { throw 'The connected Teams tenant ID is not verified. Reconnect before applying or rechecking a batch.' }
    return $script:TeamsTenantId.ToLowerInvariant()
}
function New-ToolkitBatch {
    $tenantKey = Get-ToolkitTenantKey
    $ticket = (Read-Host 'Optional ticket reference (Enter to skip; 0 to cancel)').Trim()
    if ($ticket -eq '0') { return }
    if ($ticket -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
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
    $parsed = ConvertFrom-Json -InputObject ('{"value":' + $Value + '}') -ErrorAction Stop
    if ((ConvertTo-ToolkitLedgerValue $parsed.value) -cne $Value) { throw 'Noncanonical state value.' }
    return $parsed.value
}
function Export-ToolkitEvidenceCsv {
    param([string]$LiteralPath, [string[]]$Columns, [AllowEmptyCollection()][object[]]$Rows = @())
    $data = @($Rows | Where-Object { $null -ne $_ })
    if ($data.Count) {
        $data | Select-Object -Property $Columns | Export-Csv -LiteralPath $LiteralPath -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    }
    else { ('"' + ($Columns -join '","') + '"') | Set-Content -LiteralPath $LiteralPath -Encoding UTF8 -ErrorAction Stop }
}
function Get-ToolkitExportPath {
    param([string]$Prefix)
    Initialize-OutputDirectories
    $stamp = Get-Date -Format 'yyyyMMdd-HHmmss'
    $path = Join-Path $script:ExportDirectory "$Prefix-$stamp.csv"
    $index = 0
    while (Test-Path -LiteralPath $path) { $index++; $path = Join-Path $script:ExportDirectory "$Prefix-$stamp-$index.csv" }
    return $path
}
function Add-ToolkitBatchStep {
    param($Batch, [int]$RowNumber, [string]$Operation, [string]$Step, $Target, $Outcome, [string]$AuditAction)
    $record = [pscustomobject][ordered]@{
        SchemaVersion = '1'; Service = $script:CurrentService; TenantKey = $Batch.TenantKey; ToolVersion = $script:ToolVersion
        BatchId = $Batch.Id; TicketRef = $Batch.Ticket; RowNumber = $RowNumber; CorrelationId = $Outcome.CorrelationId
        Operation = $Operation; Step = $Step; TargetId = $Target.ObjectId; TargetIdentity = $Target.Identity
        SubjectId = ''; SubjectIdentity = ''
        Previous = ConvertTo-ToolkitLedgerValue $Outcome.Previous; Requested = ConvertTo-ToolkitLedgerValue $Outcome.Requested
        Observed = ConvertTo-ToolkitLedgerValue $Outcome.Observed; WriteAccepted = $Outcome.WriteAccepted; Verified = $Outcome.Verified
        Result = $Outcome.Result; Reason = Protect-EvidenceError $Outcome.Reason; ObservedAtUtc = ([datetimeoffset]$Outcome.ObservedAtUtc).ToString('o')
    }
    $Batch.Rows.Add($record)
    $details = "BatchId=$($Batch.Id);RowNumber=$RowNumber;Step=$Step"
    if ($Batch.Ticket) { $details += ";TicketRef=$($Batch.Ticket)" }
    try {
        Write-AuditRecord -Action $AuditAction -Target $Target -Permission $Step -PreviousState $Outcome.Previous `
            -RequestedState $Outcome.Requested -Result $Outcome.Result -Verified $Outcome.Verified -CorrelationId $Outcome.CorrelationId `
            -Details $details -ErrorMessage $record.Reason
    }
    catch { Write-Warning ('Audit append failed; the tenant outcome is unchanged: ' + (Protect-EvidenceError (Get-ExceptionText $_))) }
}
function Export-ToolkitBatch {
    param($Batch)
    try {
        $path = Get-ToolkitExportPath "Batch-Steps-v1-$($Batch.Id)"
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
    $shape = '^{0}(?:,{0}){{{1}}}$' -f '(?:"(?:[^"\r\n]|"")*")?', ($columns.Count - 1)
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
        $rowKey = "$($row.TargetId)|$($row.TargetIdentity)"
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
            $value = $live.Value; $reason = $live.Reason; $status = $live.Status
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
    $outPath = Get-ToolkitExportPath "Batch-Recheck-$($original[0].BatchId)"
    Export-ToolkitEvidenceCsv -LiteralPath $outPath -Rows $rows -Columns @('BatchId','Service','TenantKey','RowNumber','CorrelationId',
        'Operation','Step','TargetIdentity','SubjectIdentity','Requested','OriginalResult','CurrentObserved','RecheckStatus','Reason','ObservedAtUtc','ObservedAtLocal')
    $rows | Format-Table RowNumber, Step, OriginalResult, CurrentObserved, RecheckStatus, Reason -Wrap | Out-Host
    Write-Host ("Rechecked {0} of {1} step(s). Current state does not establish the cause of the change. New report: {2}" -f $rows.Count,$original.Count,$outPath)
    return $outPath
}
function Invoke-ToolkitBatchRecheckMenu {
    $path = Read-TeamsCsvPath -Purpose 'recheck an existing Batch-Steps-v1 ledger (read-only)'
    if (-not $path) { return }
    $all = Confirm-Action -Prompt 'Include previously verified steps? No means unresolved steps only' -Default No
    Invoke-ToolkitBatchRecheck -Path $path -IncludeVerified:$all | Out-Null
}
function Assert-ToolkitLedgerStep {
    param($Row, $Requested, $Previous, $Observed)
    $allowed = switch -CaseSensitive ($Row.Operation) {
        'TeamsMeetingPolicy' { @('TeamsMeetingPolicy') }
        'TeamsVoice' { @('PrimaryPhoneNumber','TenantDialPlan','OnlineVoiceRoutingPolicy','TeamsSurvivableBranchAppliancePolicy') }
    }
    if ($Row.Step -cnotin $allowed) { throw 'Unknown Teams operation/step pair.' }
    if (($Row.TargetIdentity -notmatch '^[^@\s|,]+@[^@\s|,]+\.[^@\s|,]+$' -and -not (Test-ToolkitGuid $Row.TargetIdentity)) -or
        ($Row.TargetId -and -not (Test-ToolkitGuid $Row.TargetId)) -or $Row.SubjectId -or $Row.SubjectIdentity) {
        throw 'Expected one Teams UPN or object GUID, with no separate subject.'
    }
    if ($null -eq $Requested) { throw 'Missing requested Teams state.' }
    if ($Row.Step -eq 'PrimaryPhoneNumber') {
        if ($Requested -isnot [string] -or $Requested -notmatch '^\+[1-9][0-9]{6,14}(;ext=[0-9]{1,10})?\|(DirectRouting|CallingPlan|OperatorConnect)\|Primary$') {
            throw 'Expected canonical E.164[;ext=...]|type|Primary.'
        }
        foreach ($state in @($Previous,$Observed)) {
            if ($null -ne $state -and ($state -isnot [string] -or ($state -and $state -notmatch '^\+[1-9][0-9]{6,14}(;ext=[0-9]{1,10})?\|[A-Za-z]+\|[A-Za-z]+$'))) {
                throw 'Invalid recorded phone state.'
            }
        }
    }
    else {
        foreach ($state in @($Requested,$Previous,$Observed)) {
            if ($null -ne $state -and ($state -isnot [string] -or $state -match '[\x00-\x1f\x7f]' -or $state.Length -gt 256 -or
                $state -match '^(?i:Tag:|Global$)' -or $state -cne $state.Trim())) { throw 'Invalid canonical Teams policy name.' }
        }
    }
}
function Get-ToolkitLiveBatchState {
    param($Row,[hashtable]$Cache)
    $key = "$($Row.TargetIdentity)|$($Row.TargetId)"
    if (-not $Cache.ContainsKey($key)) {
        try {
            $users = @(Invoke-ReadWithRetry -Operation 'Read prior Teams target' -ScriptBlock {
                Get-CsOnlineUser -Identity $Row.TargetIdentity -ErrorAction Stop
            } | Where-Object { $null -ne $_ })
        }
        catch {
            if ((Get-ExceptionText $_) -notmatch '(?i)(not found|cannot be found|could not be found|does not exist|no (?:matching )?(?:Microsoft Teams |Teams )?user)') { throw }
            $users = @()
        }
        if (-not $users.Count -and $Row.TargetId -and $Row.TargetId -ine $Row.TargetIdentity) {
            $users = @(Invoke-ReadWithRetry -Operation 'Read prior Teams target by stable ID' -ScriptBlock {
                Get-CsOnlineUser -Identity $Row.TargetId -ErrorAction Stop
            } | Where-Object { $null -ne $_ })
        }
        if ($users.Count -ne 1) { throw 'Exactly one live Teams user was not returned.' }
        $target = New-TeamsTargetFromOnlineUser $users[0] $Row.TargetIdentity
        if ($Row.TargetId -and -not $target.ObjectId) { throw 'The expected stable ID was not exposed by the live read.' }
        $Cache[$key] = $target
    }
    $target = $Cache[$key]
    if ($Row.TargetId -and $Row.TargetId -ine $target.ObjectId) { return @{ Value=$null; Status='IdentityMismatch'; Reason='The selected address now identifies a different Teams user.' } }
    if ($Row.Step -eq 'PrimaryPhoneNumber') {
        $parts = $Row.RequestedValue -split '\|'
        $assignments = @(Invoke-ReadWithRetry -Operation 'Read prior Teams phone assignment' -ScriptBlock {
            Get-CsPhoneNumberAssignment -AssignedPstnTargetId $target.Identity -ErrorAction Stop
        })
        $state = Get-TeamsPrimaryPhoneState $target $parts[0] $parts[1] $assignments
        $recheckStatus = switch -CaseSensitive ($state.Status) {
            'Match' { 'NowMatches' }
            'IdentityMismatch' { 'IdentityMismatch' }
            { $_ -cin @('Different', 'Conflict') } { 'StillDifferent' }
            default { 'Unavailable' }
        }
        return @{ Value=$state.State; Status=$recheckStatus; Reason=$state.Reason }
    }
    $value = Get-TeamsDirectPolicyValue $target.Raw $Row.Step
    $reason = if ($Row.Step -eq 'TeamsMeetingPolicy') { 'Direct assignment only; an effective group policy may still apply.' } else { '' }
    $recheckStatus = if ((ConvertTo-ToolkitLedgerValue $value) -ieq $Row.Requested) { 'NowMatches' } else { 'StillDifferent' }
    return @{ Value=$value; Status=$recheckStatus; Reason=$reason }
}
function Get-LiveTeamsSelectedUser {
    param($Target)

    $users = @(Invoke-ReadWithRetry -Operation ("Read the selected Teams user {0}" -f $Target.Identity) -ScriptBlock {
        Get-CsOnlineUser -Identity $Target.Identity -ErrorAction Stop
    } | Where-Object { $null -ne $_ })
    if ($users.Count -ne 1) { throw 'Teams did not return one live user for the selected identity.' }
    $user = $users[0]
    $objectId = Get-TeamsOnlineUserObjectId $user
    if ($Target.ObjectId -and $Target.ObjectId -ine $objectId) {
        if ($objectId) { throw 'Teams user identity mismatch: the selected identity now resolves to a different object. Resolve the user again.' }
        throw 'The selected Teams stable identity could not be confirmed.'
    }
    return $user
}
function Get-TeamsUserConfiguration {
    param([Parameter(Mandatory = $true)]$Target)

    $user = Get-LiveTeamsSelectedUser $Target
    $phoneAssignments = @()
    $phoneStatus = 'Complete'
    $phoneError = ''
    try {
        if (-not (Get-Command Get-CsPhoneNumberAssignment -ErrorAction SilentlyContinue)) { throw 'Get-CsPhoneNumberAssignment is unavailable.' }
        $phoneAssignments = @(Invoke-ReadWithRetry -Operation ("Teams phone-number read for {0}" -f $Target.Identity) -ScriptBlock {
            Get-CsPhoneNumberAssignment -AssignedPstnTargetId $Target.Identity -ErrorAction Stop
        } | Where-Object { $null -ne $_ })
    }
    catch {
        $phoneStatus = 'Unavailable'
        $phoneError = Protect-EvidenceError (Get-ExceptionText $_)
    }

    $policyIndex = Get-TeamsPolicyAssignmentIndex -Identity $Target.Identity -PolicyTypes @('TeamsMeetingPolicy','TenantDialPlan','OnlineVoiceRoutingPolicy','CallingLineIdentity')
    $meeting = $policyIndex.TeamsMeetingPolicy
    $dialPlan = $policyIndex.TenantDialPlan
    $voiceRouting = $policyIndex.OnlineVoiceRoutingPolicy

    return [pscustomobject]@{
        RawUser                    = $user
        PhoneAssignments           = @($phoneAssignments)
        PhoneStatus                = $phoneStatus
        PhoneReason                = $phoneError
        Policies                   = $policyIndex
        ObservedAtUtc              = [datetime]::UtcNow
        MeetingDirect              = ConvertTo-TeamsPolicyName (Get-SafeProperty $user 'TeamsMeetingPolicy')
        MeetingEffective           = $meeting.PolicyName
        MeetingSource              = $meeting.Source
        TenantDialPlanDirect       = ConvertTo-TeamsPolicyName (Get-SafeProperty $user 'TenantDialPlan')
        TenantDialPlanEffective    = $dialPlan.PolicyName
        TenantDialPlanSource       = $dialPlan.Source
        VoiceRoutingDirect         = ConvertTo-TeamsPolicyName (Get-SafeProperty $user 'OnlineVoiceRoutingPolicy')
        VoiceRoutingEffective      = $voiceRouting.PolicyName
        VoiceRoutingSource         = $voiceRouting.Source
        SbaDirect                  = ConvertTo-TeamsPolicyName (Get-SafeProperty $user 'TeamsSurvivableBranchAppliancePolicy')
        OnPremLineUri              = ConvertTo-PlainString (Get-SafeProperty $user 'OnPremLineUri')
        LineUri                    = ConvertTo-PlainString (Get-SafeProperty $user 'LineUri')
        EnterpriseVoiceEnabled     = Get-SafeProperty $user 'EnterpriseVoiceEnabled'
        FeatureTypes               = ConvertTo-StringList (Get-SafeProperty $user 'FeatureTypes')
    }
}
function Show-TeamsUserConfiguration {
    param([Parameter(Mandatory = $true)]$Target)

    $configuration = Get-TeamsUserConfiguration -Target $Target
    $phoneText = if ($configuration.PhoneStatus -ne 'Complete') { 'Unavailable: ' + $configuration.PhoneReason }
    elseif (-not $configuration.PhoneAssignments.Count) { 'No assigned number returned' }
    else { @($configuration.PhoneAssignments | ForEach-Object {
        $number = ConvertTo-PlainString (Get-SafeProperty $_ 'TelephoneNumber')
        $type = ConvertTo-PlainString (Get-SafeProperty $_ 'NumberType')
        $category = ConvertTo-PlainString (Get-SafeProperty $_ 'AssignmentCategory')
        if ($number) { '{0} ({1}, {2})' -f $number, $type, $category }
    }) -join ', ' }

    Write-Host ''
    Write-Host 'Microsoft Teams user configuration' -ForegroundColor Cyan
    [pscustomobject][ordered]@{
        DisplayName                = $Target.DisplayName
        UserPrincipalName          = $Target.Identity
        ObjectId                   = $Target.ObjectId
        PhoneNumber                = $phoneText
        LineUri                    = $configuration.LineUri
        OnPremLineUri              = $configuration.OnPremLineUri
        EnterpriseVoiceEnabled     = $configuration.EnterpriseVoiceEnabled
        TeamsMeetingPolicyDirect   = if ($configuration.MeetingDirect) { $configuration.MeetingDirect } else { 'None returned (see effective source)' }
        TeamsMeetingPolicyEffective = $configuration.MeetingEffective
        TeamsMeetingPolicySource   = $configuration.MeetingSource
        TenantDialPlanDirect       = if ($configuration.TenantDialPlanDirect) { $configuration.TenantDialPlanDirect } else { 'None returned (see effective source)' }
        TenantDialPlanEffective    = $configuration.TenantDialPlanEffective
        TenantDialPlanSource       = $configuration.TenantDialPlanSource
        VoiceRoutingPolicyDirect   = if ($configuration.VoiceRoutingDirect) { $configuration.VoiceRoutingDirect } else { 'None returned (see effective source)' }
        VoiceRoutingPolicyEffective = $configuration.VoiceRoutingEffective
        VoiceRoutingPolicySource   = $configuration.VoiceRoutingSource
        SbaPolicyDirect            = if ($configuration.SbaDirect) { $configuration.SbaDirect } else { 'None' }
    } | Format-List | Out-Host
}
function Select-TeamsMeetingPolicy {
    if (-not (Initialize-TeamsPolicyDirectory)) { return }
    $policies = @($script:TeamsPolicyCache.MeetingPolicies |
        ForEach-Object {
            $name = ConvertTo-TeamsPolicyName $_
            if ($name -and $name -ne 'Global') {
                [pscustomobject]@{
                    Name           = $name
                    Classification = Get-TeamsMeetingPolicyClassification -PolicyName $name
                    Raw            = $_
                }
            }
        } |
        Sort-Object Name)

    Write-Host ''
    Write-Host 'Teams meeting policy' -ForegroundColor Cyan
    Write-Host '[1] Global / Org-wide default'
    Write-Host '    Removes the direct meeting-policy assignment.'
    for ($index = 0; $index -lt $policies.Count; $index++) {
        $option = $index + 2
        Write-Host ("[{0}] {1}" -f $option, $policies[$index].Name)
        if ($policies[$index].Classification -ne 'Approved tenant policy') {
            Write-Host ("    {0}" -f $policies[$index].Classification) -ForegroundColor Yellow
        }
    }
    Show-ToolkitNavigationOptions -Service Teams -BackLabel 'Cancel'

    while ($true) {
        $selectionText = (Read-Host 'Selection').Trim()
        if ($selectionText -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
        $selection = 0
        if (-not [int]::TryParse($selectionText, [ref]$selection)) {
            Write-Warning 'Enter one of the displayed policy numbers.'
            continue
        }
        if ($selection -eq 0) { return $null }
        if ($selection -eq 1) {
            return [pscustomobject]@{
                Name           = 'Global'
                GrantName      = $null
                Classification = 'Approved tenant policy'
                Raw            = $script:TeamsPolicyCache.MeetingPolicies | Where-Object { (ConvertTo-TeamsPolicyName $_) -eq 'Global' } | Select-Object -First 1
            }
        }
        $arrayIndex = $selection - 2
        if ($arrayIndex -ge 0 -and $arrayIndex -lt $policies.Count) {
            return [pscustomobject]@{
                Name           = $policies[$arrayIndex].Name
                GrantName      = $policies[$arrayIndex].Name
                Classification = $policies[$arrayIndex].Classification
                Raw            = $policies[$arrayIndex].Raw
            }
        }
        Write-Warning 'Enter one of the displayed policy numbers.'
    }
}
function Show-TeamsMeetingPolicyPreview {
    param([Parameter(Mandatory = $true)]$Policy)

    Write-Host ''
    Write-Host 'Selected meeting policy' -ForegroundColor Cyan
    [pscustomobject][ordered]@{
        Policy                   = if ($Policy.Name -eq 'Global') { 'Global / Org-wide default' } else { $Policy.Name }
        Classification           = $Policy.Classification
        CloudRecording           = Get-SafeProperty $Policy.Raw 'AllowCloudRecording'
        Transcription            = Get-SafeProperty $Policy.Raw 'AllowTranscription'
        MeetingChat              = Get-SafeProperty $Policy.Raw 'MeetingChatEnabledType'
        ExternalMeetingChat      = Get-SafeProperty $Policy.Raw 'AllowExternalNonTrustedMeetingChat'
        ScreenSharing            = Get-SafeProperty $Policy.Raw 'ScreenSharingMode'
        ParticipantRequestControl = Get-SafeProperty $Policy.Raw 'AllowParticipantGiveRequestControl'
    } | Format-List | Out-Host
    Write-Host 'The complete meeting policy is assigned; individual recording or chat properties are not mixed between policies.'
}
function ConvertTo-TeamsDirectPolicyName {
    param($Policy)
    $name = (ConvertTo-TeamsPolicyName $Policy).Trim()
    if ($name -eq 'Global') { return '' }
    return $name
}
function New-TeamsComparisonField {
    param($Value, [string]$Source, [string]$Status = 'Complete', [string]$Reason = '')
    return [pscustomobject]@{ Value = $Value; Source = $Source; Status = $Status; Reason = $Reason }
}
function Test-DistinctTeamsUsers {
    param($Left, $Right)
    return ($Left.Identity -ine $Right.Identity -and (-not ($Left.ObjectId -and $Right.ObjectId) -or $Left.ObjectId -ine $Right.ObjectId))
}
function Get-TeamsDialNormalization {
    param($Target, [string]$DialedInput)
    $source = 'Test-CsEffectiveTenantDialPlan'
    $command = Get-Command $source -ErrorAction SilentlyContinue
    if (-not $command -or -not $command.Parameters.ContainsKey('Identity') -or -not $command.Parameters.ContainsKey('DialedNumber')) {
        return [pscustomobject]@{ Status = 'Unavailable'; Number = ''; Rule = ''; Reason = 'This module does not expose normalization by user.' }
    }
    try {
        $results = @(Invoke-ReadWithRetry -Operation 'Test dialed digits against the effective tenant dial plan' -ScriptBlock {
            Test-CsEffectiveTenantDialPlan -Identity $Target.Identity -DialedNumber $DialedInput -ErrorAction Stop
        } | Where-Object { $null -ne $_ })
        if ($results.Count -ne 1) { throw 'Normalization did not return exactly one result.' }
        $number = Get-SafeProperty $results[0] 'TranslatedNumber'
        if (-not $number) { $number = Get-SafeProperty $results[0] 'NormalizedNumber' }
        if (-not $number) { throw 'The normalization result did not expose a translated number.' }
        $rule = Get-SafeProperty $results[0] 'MatchingRule'
        $name = Get-SafeProperty $rule 'Name'
        return [pscustomobject]@{
            Status = 'Complete'; Number = ConvertTo-PlainString $number
            Rule = if ($name) { ConvertTo-PlainString $name } else { ConvertTo-PlainString $rule }
            Reason = ''
        }
    }
    catch { return [pscustomobject]@{ Status = 'Unavailable'; Number = ''; Rule = ''; Reason = Protect-EvidenceError (Get-ExceptionText $_) } }
}
function Get-TeamsCallerIdMetadata {
    param([string]$Policy, [hashtable]$Cache)
    if (-not $Cache.ContainsKey($Policy)) {
        try {
            $command = Get-Command Get-CsCallingLineIdentity -ErrorAction SilentlyContinue
            if (-not $command -or -not $command.Parameters.ContainsKey('Identity')) { throw 'Get-CsCallingLineIdentity by identity is unavailable.' }
            $policies = @(Invoke-ReadWithRetry -Operation 'Read selected caller-ID policy definition' -ScriptBlock {
                Get-CsCallingLineIdentity -Identity $Policy -ErrorAction Stop
            } | Where-Object { $null -ne $_ })
            if ($policies.Count -ne 1 -or (ConvertTo-TeamsPolicyName $policies[0]) -ine $Policy) { throw 'One matching policy definition was not returned.' }
            $Cache[$Policy] = @{ Value = $policies[0]; Reason = '' }
        }
        catch { $Cache[$Policy] = @{ Value = $null; Reason = Protect-EvidenceError (Get-ExceptionText $_) } }
    }
    return $Cache[$Policy]
}
function Get-TeamsUserComparisonSnapshot {
    param($Target, [string]$DialedInput, [hashtable]$PolicyDefinitions)
    $fields = [ordered]@{}
    try { $config = Get-TeamsUserConfiguration $Target }
    catch {
        return [pscustomobject]@{ Target = $Target; ObservedAtUtc = [datetime]::UtcNow; Fields = $fields; Reason = Protect-EvidenceError (Get-ExceptionText $_) }
    }
    $phoneRecords = @($config.PhoneAssignments | ForEach-Object { Get-TeamsPhoneAssignmentRecord $_ })
    $phoneStatus = $config.PhoneStatus
    $phoneReason = $config.PhoneReason
    if ($phoneStatus -eq 'Complete' -and @($phoneRecords | Where-Object {
        -not $_.PhoneNumber -or -not $_.NumberType -or -not $_.Category -or -not (Test-TeamsPhoneAssignedTarget $Target $_.AssignedTarget)
    }).Count) {
        $phoneStatus = 'Partial'
        $phoneReason = 'Some phone assignments did not expose a usable number, type, category or matching target.'
    }
    $phoneValues = @($phoneRecords | ForEach-Object { '{0} | {1} | {2}' -f $(if ($_.PhoneNumber) { $_.PhoneNumber } else { $_.RawNumber }), $_.NumberType, $_.Category })
    $fields.PhoneAssignments = New-TeamsComparisonField $phoneValues 'Get-CsPhoneNumberAssignment (number | type | category)' $phoneStatus $phoneReason
    foreach ($field in @('OnPremLineUri','EnterpriseVoiceEnabled','TeamsMeetingPolicy','TenantDialPlan','OnlineVoiceRoutingPolicy',
        'TeamsSurvivableBranchAppliancePolicy','CallingLineIdentity')) {
        $isPolicy = $field -notin @('OnPremLineUri','EnterpriseVoiceEnabled')
        $fieldName = if ($isPolicy) { "$field direct" } else { $field }
        $property = $config.RawUser.PSObject.Properties[$field]
        if ($property -and ($null -ne $property.Value -or $field -ne 'EnterpriseVoiceEnabled')) {
            $value = if ($isPolicy) {
                $name = ConvertTo-TeamsDirectPolicyName $property.Value
                if ($name) { $name } else { 'None (no direct assignment)' }
            }
            elseif ($field -eq 'OnPremLineUri' -and $property.Value) {
                try { ConvertTo-TeamsPhoneNumberSearchValue ([string]$property.Value) }
                catch { if (Test-ToolkitNavigationException $_) { throw }; $property.Value }
            }
            else { $property.Value }
            $fields[$fieldName] = New-TeamsComparisonField $value 'Get-CsOnlineUser'
        }
        else { $fields[$fieldName] = New-TeamsComparisonField $null 'Get-CsOnlineUser' 'Unavailable' 'Property was not returned.' }
    }
    foreach ($type in @('TeamsMeetingPolicy','TenantDialPlan','OnlineVoiceRoutingPolicy','CallingLineIdentity')) {
        $policy = $config.Policies[$type]
        $status = if ($policy.Status -eq 'Unavailable') { 'Unavailable' } else { 'Complete' }
        $value = if ($status -eq 'Complete') { $policy.PolicyName }
        $fields["$type effective"] = New-TeamsComparisonField $value 'Get-CsUserPolicyAssignment' $status $policy.Reason
        $fields["$type assignment sources"] = New-TeamsComparisonField $policy.SourceItems 'Get-CsUserPolicyAssignment' $policy.Status $policy.Reason
    }
    $callerPolicy = $config.Policies.CallingLineIdentity
    $metadata = if ($callerPolicy.Status -ne 'Unavailable' -and $callerPolicy.PolicyName) {
        Get-TeamsCallerIdMetadata $callerPolicy.PolicyName $PolicyDefinitions
    } else { @{ Value = $null; Reason = 'Effective caller-ID policy was not returned.' } }
    foreach ($field in @('CallingIDSubstitute','EnableUserOverride','BlockIncomingPstnCallerID')) {
        $prop = if ($metadata.Value) { $metadata.Value.PSObject.Properties[$field] }
        $fields["Caller ID $field"] = if ($prop -and $null -ne $prop.Value) {
            New-TeamsComparisonField $prop.Value 'Get-CsCallingLineIdentity'
        } else { New-TeamsComparisonField $null 'Get-CsCallingLineIdentity' 'Unavailable' $(if ($metadata.Reason) { $metadata.Reason } else { 'Property not returned.' }) }
    }
    if ($DialedInput) {
        $normalized = Get-TeamsDialNormalization $Target $DialedInput
        $fields["Normalized dialed input ($DialedInput)"] = New-TeamsComparisonField $normalized.Number 'Test-CsEffectiveTenantDialPlan' $normalized.Status $normalized.Reason
        $fields['Matching normalization rule'] = if ($normalized.Rule) { New-TeamsComparisonField $normalized.Rule 'Test-CsEffectiveTenantDialPlan' }
            else { New-TeamsComparisonField $null 'Test-CsEffectiveTenantDialPlan' 'Unavailable' $(if ($normalized.Reason) { $normalized.Reason } else { 'Matching rule not returned.' }) }
    }
    return [pscustomobject]@{ Target = $Target; ObservedAtUtc = $config.ObservedAtUtc; Fields = $fields; Reason = '' }
}
function ConvertTo-TeamsComparisonKey {
    param($Value)
    if ($null -eq $Value) { return 'null' }
    if ($Value -is [array]) {
        $set = @($Value | ForEach-Object { ([string]$_).Trim().ToLowerInvariant() } | Sort-Object -Unique)
        return (ConvertTo-Json -InputObject $set -Compress)
    }
    return (ConvertTo-Json -InputObject $Value -Compress)
}
function Compare-TeamsUserSnapshots {
    param($Left, $Right)
    if (-not (Test-DistinctTeamsUsers $Left.Target $Right.Target)) { throw 'Select two distinct Teams users.' }
    $keys = @($Left.Fields.Keys) + @($Right.Fields.Keys)
    if (-not $keys.Count) { $keys = @('User configuration') }
    foreach ($field in @($keys | Select-Object -Unique)) {
        $a = $Left.Fields[$field]; $b = $Right.Fields[$field]
        $aValue = Get-SafeProperty $a 'Value'
        $bValue = Get-SafeProperty $b 'Value'
        # Read the original properties so a complete empty array is distinct from a null scalar.
        if ($a) { $aValue = $a.Value }
        if ($b) { $bValue = $b.Value }
        $comparison = 'Unknown'
        $reasons = @()
        if (-not $a -or $a.Status -ne 'Complete') { $reasons += 'Left: ' + $(if ($a) { $a.Reason } else { $Left.Reason }) }
        if (-not $b -or $b.Status -ne 'Complete') { $reasons += 'Right: ' + $(if ($b) { $b.Reason } else { $Right.Reason }) }
        if (-not $reasons.Count) {
            $comparison = if ((ConvertTo-TeamsComparisonKey $aValue) -ieq (ConvertTo-TeamsComparisonKey $bValue)) { 'Same' } else { 'Different' }
        }
        [pscustomobject][ordered]@{
            Field = $field; LeftValue = if ($aValue -is [array]) { $aValue -join '; ' } else { $aValue }
            RightValue = if ($bValue -is [array]) { $bValue -join '; ' } else { $bValue }
            LeftSource = Get-SafeProperty $a 'Source'; RightSource = Get-SafeProperty $b 'Source'
            Comparison = $comparison; Reason = $reasons -join '; '
            LeftIdentity = $Left.Target.Identity; LeftId = $Left.Target.ObjectId; RightIdentity = $Right.Target.Identity; RightId = $Right.Target.ObjectId
            LeftObservedAtUtc = $Left.ObservedAtUtc.ToString('o'); RightObservedAtUtc = $Right.ObservedAtUtc.ToString('o')
            LeftObservedAtLocal = ([datetimeoffset]$Left.ObservedAtUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz')
            RightObservedAtLocal = ([datetimeoffset]$Right.ObservedAtUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz')
        }
    }
}
function Invoke-TeamsUserComparison {
    param($Left)
    if (-not $Left) { Write-Host 'Select the first Teams user.'; $Left = Read-TeamsUser }
    if (-not $Left) { return }
    Write-Host 'Select a different Teams user.'
    $right = Read-TeamsUser
    if (-not $right) { return }
    if (-not (Test-DistinctTeamsUsers $Left $right)) { Write-Warning 'The two selections identify the same user.'; return }
    Write-Host ("Left: {0} <{1}> | Right: {2} <{3}>" -f $Left.DisplayName,$Left.Identity,$right.DisplayName,$right.Identity)
    $dialed = (Read-Host 'Optional identical dialed digits to normalize for both users (Enter to skip, 0 to cancel)').Trim()
    if ($dialed -eq '0') { return }
    if ($dialed -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
    if ($dialed -and $dialed -notmatch '^\+?[0-9*#]{1,32}(;ext=[0-9]{1,10})?$') { throw 'Enter dialed digits, optionally with a leading + or extension.' }
    $policyDefinitions = @{}
    $a = Get-TeamsUserComparisonSnapshot $Left $dialed $policyDefinitions
    $b = Get-TeamsUserComparisonSnapshot $right $dialed $policyDefinitions
    $rows = @(Compare-TeamsUserSnapshots $a $b)
    $different = @($rows | Where-Object Comparison -ne 'Same')
    Write-Host ("Compared at {0} / {1} (local). Differences or unknowns: {2}." -f $rows[0].LeftObservedAtLocal,$rows[0].RightObservedAtLocal,$different.Count)
    if ($dialed) { Write-Host 'Normalization only. No call was placed; routing, carrier acceptance and call completion were not tested.' }
    $columns = @('Field','LeftValue','RightValue','LeftSource','RightSource','Comparison','Reason')
    $different | Format-Table -Property $columns -Wrap | Out-Host
    if (Confirm-Action -Prompt 'Show all fields, including matching values?' -Default No) {
        $rows | Format-Table -Property $columns -Wrap | Out-Host
    }
    $target = [pscustomobject]@{ Type = 'ReadOnlyComparison'; Identity = $Left.Identity }
    try {
        $unknown = @($rows | Where-Object Comparison -eq 'Unknown').Count
        Write-AuditRecord -Action 'CompareTeamsUsers' -Target $target -Subject $right -Result $(if ($unknown) { 'Partial' } else { 'Success' }) `
            -Verified ($unknown -eq 0) -Details ("Scope=TwoUsers;Fields={0};Unknown={1};NormalizationRequested={2}" -f $rows.Count,$unknown,[bool]$dialed)
    }
    catch { Write-Warning ('Could not append the comparison audit: ' + (Protect-EvidenceError (Get-ExceptionText $_))) }
    if (Confirm-Action -Prompt 'Export this comparison snapshot to CSV?' -Default No) {
        Export-TeamsBulkRows -Rows $rows -Prefix 'TeamsUserComparison' | Out-Null
    }
}
function Get-TeamsDirectPolicyValue {
    param($User, [string]$PropertyName)
    if ($null -eq $User -or -not $User.PSObject.Properties[$PropertyName]) {
        throw ("Teams did not expose the direct {0} property." -f $PropertyName)
    }
    return (ConvertTo-TeamsDirectPolicyName (Get-SafeProperty $User $PropertyName))
}
function New-TeamsChangeOutcome {
    param([string]$Step, $Previous, $Requested, $Observed, $WriteAccepted, [string]$Result, [string]$Reason = '',
        [string]$CorrelationId = ([guid]::NewGuid().ToString()))
    return [pscustomobject][ordered]@{
        Step = $Step; Previous = $Previous; Requested = $Requested; Observed = $Observed; WriteAccepted = $WriteAccepted
        Result = $Result; Verified = $Result -in @('Success', 'SuccessAfterVerification', 'NoChange')
        Reason = $Reason; CorrelationId = $CorrelationId; ObservedAtUtc = [datetime]::UtcNow
    }
}
function Get-TeamsChangeAggregate {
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
function Invoke-TeamsVerifiedStep {
    param($Target, [string]$Action, [string]$Step, $Previous, $Requested, [scriptblock]$ReadState,
        [scriptblock]$WriteAction, [int]$MaximumChecks = 6, [string]$CorrelationId = ([guid]::NewGuid().ToString()),
        [string]$Details = '', [switch]$DeferAudit, $InitialObservation)

    $structured = $PSBoundParameters.ContainsKey('InitialObservation')
    $initialMatch = if ($structured) {
        $Previous = $InitialObservation.State
        if ($InitialObservation.Status -cnotin @('Match', 'Different')) { throw $InitialObservation.Reason }
        $InitialObservation.Status -ceq 'Match'
    }
    else { $null -ne $Previous -and $Previous -ieq $Requested }
    $readObservation = {
        $reading = & $ReadState
        if ($structured) { return $reading }
        # Policy steps still verify a scalar; a phone observation must prove identity too.
        return [pscustomobject]@{
            State = $reading
            Status = if ($null -ne $reading -and $reading -ieq $Requested) { 'Match' } else { 'Different' }
            Reason = ''
        }
    }
    $observed = $Previous
    $accepted = $null
    $reason = ''
    $status = 'NoChange'
    if (-not $initialMatch) {
        $status = 'PendingPropagation'
        try { & $WriteAction | Out-Null; $accepted = $true }
        catch {
            $reason = Get-ExceptionText $_
            $rejected = $reason -match '(?i)\b(?:HTTP(?:/\d(?:\.\d)?)?\s+|status(?: code)?\s*[:=]?\s*|^\s*)(400|401|403|404|409|429)\b|access (?:is )?denied|unauthorized|invalid (?:parameter|argument)|too many requests|rejected'
            $accepted = if ($rejected) { $false }
            $status = if ($rejected) { 'Failed' } else { 'VerificationFailed' }
            try {
                $observation = & $readObservation
                $observed = $observation.State
                if ($observation.Status -ceq 'Match') { $status = 'SuccessAfterVerification'; $accepted = $null }
                elseif ($observation.Reason) { $reason += '; read after write error: ' + $observation.Reason }
            }
            catch { $observed = $null; $reason += '; read after write error failed: ' + (Get-ExceptionText $_) }
        }
        if ($accepted -eq $true) {
            for ($check = 1; $check -le $MaximumChecks; $check++) {
                try {
                    $observation = & $readObservation
                    $observed = $observation.State
                    if ($observation.Status -ceq 'Match') {
                        $status = 'Success'; $reason = ''; break
                    }
                    if ($observation.Status -cnotin @('Different', 'Conflict')) {
                        $status = 'VerificationFailed'
                        $reason = if ($observation.Reason) { 'Write accepted; read-back: ' + $observation.Reason }
                            else { 'Write accepted; read-back did not establish the requested state.' }
                        break
                    }
                    $status = 'PendingPropagation'
                    $reason = 'Write accepted; the requested state was not visible before the verification timeout.'
                    if ($observation.Reason) { $reason += ' ' + $observation.Reason }
                }
                catch {
                    $observed = $null
                    $status = 'VerificationFailed'
                    $reason = 'Write accepted; read-back failed: ' + (Get-ExceptionText $_)
                    if (-not (Test-TransientError $_)) { break }
                }
                if ($check -lt $MaximumChecks) { Start-Sleep -Seconds 5 }
            }
        }
    }
    $outcome = New-TeamsChangeOutcome $Step $Previous $Requested $observed $accepted $status $reason $CorrelationId
    if (-not $DeferAudit) {
        try {
            Write-AuditRecord -Action $Action -Target $Target -Permission $Step -PreviousState $Previous -RequestedState $Requested `
                -Result $status -Verified $outcome.Verified -CorrelationId $CorrelationId -Details $Details -ErrorMessage (Protect-EvidenceError $reason)
        }
        catch { Write-Warning ('Could not append the audit record: ' + (Get-ExceptionText $_)) }
    }
    if ($outcome.Verified) { Write-Host ("{0}: {1} (direct state verified)." -f $Step, $status) -ForegroundColor Green }
    else { Write-Warning ("{0}: {1}: {2}" -f $Step, $status, $reason) }
    return $outcome
}
function Set-TeamsMeetingPolicySafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Policy
    )

    if ($Policy.Name -ne 'Global') {
        $livePolicy = Invoke-ReadWithRetry -Operation ("Live validation of Teams meeting policy {0}" -f $Policy.Name) -ScriptBlock {
            Get-CsTeamsMeetingPolicy -Identity $Policy.Name -ErrorAction Stop
        }
        if (-not $livePolicy) {
            throw ("Teams meeting policy '{0}' no longer exists. Reload the Teams policy directory from the Teams administration menu." -f $Policy.Name)
        }
        $Policy.Raw = $livePolicy
    }

    Show-TeamsMeetingPolicyPreview -Policy $Policy
    $user = Invoke-ReadWithRetry -Operation ("Read current Teams meeting policy for {0}" -f $Target.Identity) -ScriptBlock {
        Get-CsOnlineUser -Identity $Target.Identity -ErrorAction Stop
    }
    $meetingDirect = Get-TeamsDirectPolicyValue $user 'TeamsMeetingPolicy'
    $meetingAssignment = Get-TeamsPolicyAssignmentSummary -Identity $Target.Identity -PolicyType 'TeamsMeetingPolicy'
    $previousState = if ($meetingDirect) { $meetingDirect } else { 'None (no direct assignment)' }
    $requestedState = if ($Policy.Name -eq 'Global') { 'None (clear direct; group inheritance may still apply)' } else { $Policy.Name }

    if ($meetingDirect -eq (ConvertTo-TeamsDirectPolicyName $Policy.GrantName)) {
        Write-Host 'No change is required. The requested direct meeting-policy state is already present.' -ForegroundColor Yellow
        return
    }

    if ($Policy.Classification -ne 'Approved tenant policy') {
        Write-Warning ("'{0}' is classified as: {1}." -f $Policy.Name, $Policy.Classification)
        if (-not (Confirm-Action -Prompt 'Continue despite this policy classification?' -Default No)) {
            Write-Host 'Cancelled.' -ForegroundColor Yellow
            return
        }
    }

    Write-Host ''
    Write-Host 'Teams meeting-policy change' -ForegroundColor Cyan
    [pscustomobject][ordered]@{
        User            = $Target.Identity
        CurrentDirect   = $previousState
        RequestedDirect = $requestedState
        CurrentEffective = $meetingAssignment.PolicyName
        CurrentSource   = $meetingAssignment.Source
    } | Format-List | Out-Host

    if (-not (Confirm-Action -Prompt 'Apply this Teams meeting-policy change?' -Default Yes)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return
    }

    Invoke-TeamsVerifiedStep -Target $Target -Action 'SetTeamsMeetingPolicy' -Step 'TeamsMeetingPolicy' `
        -Previous $meetingDirect -Requested (ConvertTo-TeamsDirectPolicyName $Policy.GrantName) `
        -ReadState { Get-TeamsDirectPolicyValue (Get-CsOnlineUser -Identity $Target.Identity -ErrorAction Stop) 'TeamsMeetingPolicy' } `
        -WriteAction { Grant-CsTeamsMeetingPolicy -Identity $Target.Identity -PolicyName $Policy.GrantName -ErrorAction Stop } | Out-Null
}
function Import-TeamsVoicePolicyMap {
    param([Parameter(Mandatory = $true)][string]$Path)

    $rows = @(Import-Csv -LiteralPath $Path -ErrorAction Stop)
    if ($rows.Count -eq 0) {
        throw 'The Teams voice policy map has no data rows.'
    }

    $map = @{}
    $rowNumber = 1
    foreach ($row in $rows) {
        $rowNumber++
        $site = (ConvertTo-PlainString (Get-SafeProperty $row 'Site')).Trim().ToUpperInvariant()
        $route = (ConvertTo-PlainString (Get-SafeProperty $row 'VoiceRouteType')).Trim()
        $dialPlan = (ConvertTo-PlainString (Get-SafeProperty $row 'TenantDialPlan')).Trim()
        $routingPolicy = (ConvertTo-PlainString (Get-SafeProperty $row 'VoiceRoutingPolicy')).Trim()
        $sbaPolicy = (ConvertTo-PlainString (Get-SafeProperty $row 'SbaPolicy')).Trim()
        if (-not $site -or $script:TeamsVoiceRouteTypes -notcontains $route -or -not $dialPlan -or -not $routingPolicy -or -not $sbaPolicy) {
            throw ("Voice policy map row {0} requires Site, a supported VoiceRouteType, TenantDialPlan, VoiceRoutingPolicy and SbaPolicy." -f $rowNumber)
        }

        if (-not $map.ContainsKey($site)) {
            $map[$site] = @{}
        }
        if ($map[$site].ContainsKey($route)) {
            throw ("Voice policy map row {0} duplicates site '{1}' and route '{2}'." -f $rowNumber, $site, $route)
        }
        $map[$site][$route] = [pscustomobject]@{
            Site               = $site
            VoiceRouteType     = $route
            TenantDialPlan     = $dialPlan
            VoiceRoutingPolicy = $routingPolicy
            SbaPolicy          = $sbaPolicy
        }
    }
    return $map
}
function Select-TeamsVoicePolicy {
    param(
        [Parameter(Mandatory = $true)][string]$Label,
        [AllowEmptyCollection()][object[]]$Policies
    )

    $names = @($Policies | ForEach-Object { ConvertTo-TeamsPolicyName $_ } |
        Where-Object { $_ -and $_ -ne 'Global' } | Sort-Object -Unique)
    Write-Host ''
    Write-Host $Label -ForegroundColor Cyan
    if ($names.Count -eq 0) {
        Write-Host 'No assignable policies found. This setting will stay unchanged.'
        return ''
    }
    for ($index = 0; $index -lt $names.Count; $index++) {
        Write-Host ("[{0}] {1}" -f ($index + 1), $names[$index])
    }
    Write-Host '[Enter] Leave unchanged'
    Show-ToolkitNavigationOptions -Service Teams -BackLabel 'Cancel'

    while ($true) {
        $selectionText = (Read-Host 'Policy selection').Trim()
        if (-not $selectionText) { return '' }
        if ($selectionText -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
        if ($selectionText -eq '0') { return $null }
        $selection = 0
        if ([int]::TryParse($selectionText, [ref]$selection) -and $selection -ge 1 -and $selection -le $names.Count) {
            return $names[$selection - 1]
        }
        Write-Warning 'Enter a displayed number, or press Enter to leave this setting unchanged.'
    }
}
function Get-TeamsVoicePolicyBundle {
    param(
        [Parameter(Mandatory = $true)][string]$Site,
        [Parameter(Mandatory = $true)][ValidateSet('Local', 'Mobile', 'International', 'National')][string]$VoiceRouteType
    )

    if ($script:TeamsVoicePolicyMap.ContainsKey($Site)) {
        return $script:TeamsVoicePolicyMap[$Site][$VoiceRouteType]
    }
    return $null
}
function Test-TeamsPolicyNameInCollection {
    param(
        [Parameter(Mandatory = $true)][AllowEmptyCollection()]$Collection,
        [Parameter(Mandatory = $true)][string]$ExpectedName
    )

    foreach ($item in @($Collection)) {
        if ((ConvertTo-TeamsPolicyName $item) -eq $ExpectedName) {
            return $true
        }
    }
    return $false
}
function Get-LiveTeamsPolicyIdentity {
    param(
        [Parameter(Mandatory = $true)][string]$Operation,
        [Parameter(Mandatory = $true)][scriptblock]$ScriptBlock
    )

    try {
        return @(Invoke-ReadWithRetry -Operation $Operation -ScriptBlock $ScriptBlock)
    }
    catch {
        $message = Get-ExceptionText $_
        if ($message -match '(?i)(not found|does not exist|could not find|cannot find)') {
            return @()
        }
        throw
    }
}
function Test-LiveTeamsVoicePolicyBundle {
    param([Parameter(Mandatory = $true)]$Bundle)

    Write-Host 'Validating the complete voice-policy bundle against the live tenant...' -ForegroundColor Cyan
    $checks = @(
        @{ Label = 'Tenant dial plan'; Name = $Bundle.TenantDialPlan; Command = 'Get-CsTenantDialPlan' }
        @{ Label = 'Voice routing'; Name = $Bundle.VoiceRoutingPolicy; Command = 'Get-CsOnlineVoiceRoutingPolicy' }
        @{ Label = 'SBA'; Name = $Bundle.SbaPolicy; Command = 'Get-CsTeamsSurvivableBranchAppliancePolicy' }
    )
    $validation = @(
        foreach ($check in $checks) {
            if (-not $check.Name) { continue }
            $policies = @(Get-LiveTeamsPolicyIdentity -Operation ("Live {0} validation" -f $check.Label) -ScriptBlock {
                & $check.Command -Identity $check.Name -ErrorAction Stop
            })
            [pscustomobject]@{
                PolicyType = $check.Label
                Policy     = $check.Name
                Found      = Test-TeamsPolicyNameInCollection -Collection $policies -ExpectedName $check.Name
            }
        }
    )

    Write-Host ''
    Write-Host 'Voice-policy bundle validation' -ForegroundColor Cyan
    $validation |
        Select-Object PolicyType, Policy, @{Name = 'Status'; Expression = { if ($_.Found) { 'Found' } else { 'NOT FOUND' } }} |
        Format-Table -AutoSize |
        Out-Host

    $missing = @($validation | Where-Object { -not $_.Found })
    if ($missing.Count -gt 0) {
        Write-Host 'No changes were made. Every selected policy must exist before assignment.' -ForegroundColor Red
        Write-Host 'Select current tenant policies, or update the local voice map if a mapped policy was renamed.' -ForegroundColor Yellow
        return $false
    }

    return $true
}
function Get-TeamsVoicePolicySteps {
    param($Bundle)
    return @(
        @{ Action = 'SetTeamsTenantDialPlan'; Property = 'TenantDialPlan'; Name = $Bundle.TenantDialPlan; Command = 'Grant-CsTenantDialPlan' }
        @{ Action = 'SetTeamsVoiceRoutingPolicy'; Property = 'OnlineVoiceRoutingPolicy'; Name = $Bundle.VoiceRoutingPolicy; Command = 'Grant-CsOnlineVoiceRoutingPolicy' }
        @{ Action = 'SetTeamsSbaPolicy'; Property = 'TeamsSurvivableBranchAppliancePolicy'; Name = $Bundle.SbaPolicy; Command = 'Grant-CsTeamsSurvivableBranchAppliancePolicy' }
    ) | Where-Object { $_.Name }
}
function Set-TeamsVoicePolicyBundleSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Bundle,
        [switch]$SkipConfirmation,
        [switch]$SkipLiveValidation,
        [string]$Details = '',
        [switch]$DeferAudit
    )

    if (-not $SkipLiveValidation -and -not (Test-LiveTeamsVoicePolicyBundle -Bundle $Bundle)) {
        return 'Failed'
    }

    $user = Invoke-ReadWithRetry -Operation ("Read current Teams voice policies for {0}" -f $Target.Identity) -ScriptBlock {
        Get-CsOnlineUser -Identity $Target.Identity -ErrorAction Stop
    }
    $dialPlanDirect = ConvertTo-TeamsPolicyName (Get-SafeProperty $user 'TenantDialPlan')
    $voiceRoutingDirect = ConvertTo-TeamsPolicyName (Get-SafeProperty $user 'OnlineVoiceRoutingPolicy')
    $sbaDirect = ConvertTo-TeamsPolicyName (Get-SafeProperty $user 'TeamsSurvivableBranchAppliancePolicy')
    $dialPlanPrevious = if ($dialPlanDirect) { $dialPlanDirect } else { 'None (Global fallback)' }
    $voiceRoutingPrevious = if ($voiceRoutingDirect) { $voiceRoutingDirect } else { 'None (Global fallback)' }
    $sbaPrevious = if ($sbaDirect) { $sbaDirect } else { 'None' }
    Write-Host ''
    Write-Host 'Teams voice-policy assignments' -ForegroundColor Cyan
    [pscustomobject][ordered]@{
        User                       = $Target.Identity
        Location                   = $Bundle.Site
        VoiceRoutingType           = $Bundle.VoiceRouteType
        TenantDialPlanCurrent      = $dialPlanPrevious
        TenantDialPlanRequested    = if ($Bundle.TenantDialPlan) { $Bundle.TenantDialPlan } else { 'No change' }
        VoiceRoutingCurrent        = $voiceRoutingPrevious
        VoiceRoutingRequested      = if ($Bundle.VoiceRoutingPolicy) { $Bundle.VoiceRoutingPolicy } else { 'No change' }
        SbaPolicyCurrent           = $sbaPrevious
        SbaPolicyRequested         = if ($Bundle.SbaPolicy) { $Bundle.SbaPolicy } else { 'No change' }
    } | Format-List | Out-Host

    if (-not $SkipConfirmation -and -not (Confirm-Action -Prompt 'Apply these Teams voice-policy assignments?' -Default No)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return 'Cancelled'
    }

    $stopped = $false
    foreach ($policyStep in @(Get-TeamsVoicePolicySteps $Bundle)) {
        $requested = ConvertTo-TeamsDirectPolicyName $policyStep.Name
        if ($stopped) {
            New-TeamsChangeOutcome $policyStep.Property $null $requested $null $null 'NotAttempted' 'Earlier voice step stopped the bundle.'
            continue
        }
        try {
            $previous = Get-TeamsDirectPolicyValue $user $policyStep.Property
            $outcome = Invoke-TeamsVerifiedStep -Target $Target -Action $policyStep.Action -Step $policyStep.Property `
                -Requested $requested -Previous $previous -Details "$Details;Step=$($policyStep.Property)" -DeferAudit:$DeferAudit `
                -ReadState { Get-TeamsDirectPolicyValue (Get-CsOnlineUser -Identity $Target.Identity -ErrorAction Stop) $policyStep.Property } `
                -WriteAction { & $policyStep.Command -Identity $Target.Identity -PolicyName $policyStep.Name -ErrorAction Stop }
        }
        catch {
            $outcome = New-TeamsChangeOutcome $policyStep.Property $null $requested $null $false 'Failed' (Get-ExceptionText $_)
        }
        $outcome
        if ($outcome.Result -in @('Failed', 'VerificationFailed')) {
            $stopped = $true
            Write-Warning 'Any earlier assignments were retained. Remaining assignments were not attempted.'
        }
    }
}
function Get-TeamsPhoneAssignmentRecord {
    param($Assignment)
    $number = ConvertTo-PlainString (Get-SafeProperty $Assignment 'TelephoneNumber')
    $normalized = ''
    if ($number) {
        try { $normalized = (ConvertTo-TeamsPhoneNumberSearchValue $number).ToLowerInvariant() }
        catch { if (Test-ToolkitNavigationException $_) { throw } }
    }
    return [pscustomobject]@{
        PhoneNumber = $normalized; RawNumber = $number
        NumberType = ConvertTo-PlainString (Get-SafeProperty $Assignment 'NumberType')
        Category = ConvertTo-PlainString (Get-SafeProperty $Assignment 'AssignmentCategory')
        AssignedTarget = ConvertTo-PlainString (Get-SafeProperty $Assignment 'AssignedPstnTargetId')
    }
}
function Test-TeamsPhoneAssignedTarget {
    param($Target, [string]$AssignedTarget)
    if ((Test-ToolkitGuid $AssignedTarget) -and (Test-ToolkitGuid $Target.ObjectId)) {
        return ($AssignedTarget -ieq $Target.ObjectId)
    }
    return ($AssignedTarget -and ($AssignedTarget -ieq $Target.Identity -or $AssignedTarget -ieq $Target.ObjectId))
}
function Get-TeamsPrimaryPhoneState {
    param($Target, [string]$PhoneNumber, [string]$PhoneNumberType, [AllowEmptyCollection()][object[]]$Assignments)
    $records = @($Assignments | Where-Object { $null -ne $_ } | ForEach-Object { Get-TeamsPhoneAssignmentRecord $_ })
    # These results are scoped to the selected user. Another object's record
    # is not this user's state, even when every line field matches.
    if (@($records | Where-Object { $_.AssignedTarget -and -not (Test-TeamsPhoneAssignedTarget $Target $_.AssignedTarget) }).Count) {
        return [pscustomobject]@{
            Status = 'IdentityMismatch'; Reason = 'Teams returned a phone assignment for a different target than the selected user.'
            State = $null; Records = $records
        }
    }
    $primary = @($records | Where-Object { $_.Category -ieq 'Primary' -and (Test-TeamsPhoneAssignedTarget $Target $_.AssignedTarget) })
    $line = if ($primary.Count -eq 1) { $primary[0] }
    $matching = @($records | Where-Object PhoneNumber -eq $PhoneNumber)
    $status = 'Different'
    $reason = ''
    if ($matching.Count -gt 0) {
        foreach ($record in $matching) {
            if (-not $record.AssignedTarget -or -not $record.Category -or -not $record.NumberType) {
                $status = 'Unknown'; $reason = 'Teams did not expose the assignment target, category or type for this number.'
                break
            }
            if ($record.Category -ine 'Primary' -or $record.NumberType -ine $PhoneNumberType) {
                $status = 'Conflict'; $reason = "The requested number already has an incompatible assignment ($($record.Category), $($record.NumberType)). Review it separately; no secondary line will be changed."
                $line = $record
                break
            }
            $status = 'Match'
        }
        if ($status -eq 'Match' -and ($primary.Count -ne 1 -or $matching.Count -ne 1)) {
            $status = 'Unknown'; $reason = 'The exact number or current primary assignment was returned more than once.'
        }
    }
    elseif ($primary.Count -gt 1 -or @($records | Where-Object { -not $_.PhoneNumber -or -not $_.Category -or -not $_.AssignedTarget }).Count -or
        ($line -and -not $line.NumberType)) {
        $status = 'Unknown'; $reason = 'Current primary number or assignment category is unavailable.'
    }
    $current = if ($status -eq 'Match') { "$PhoneNumber|$PhoneNumberType|Primary" }
        elseif ($status -eq 'Unknown') { $null }
        elseif ($line) { '{0}|{1}|{2}' -f $line.PhoneNumber, $line.NumberType, $line.Category }
        else { '' }
    return [pscustomobject]@{ Status = $status; Reason = $reason; State = $current; Records = $records }
}
function Read-TeamsPhoneNumber {
    while ($true) {
        $phoneNumber = (Read-Host 'Primary phone number in E.164 format, for example +12025550101 (0 to cancel)').Trim()
        if ($phoneNumber -eq '0') { return '' }
        if ($phoneNumber -match '^\+[1-9][0-9]{6,14}(;ext=[0-9]{1,10})?$') {
            return $phoneNumber
        }
        Write-Warning 'Enter a complete E.164 phone number beginning with +, optionally followed by ;ext=number.'
    }
}
function Select-TeamsPhoneNumberType {
    Write-Host ''
    Write-Host 'Phone number type' -ForegroundColor Cyan
    for ($index = 0; $index -lt $script:TeamsPhoneNumberTypes.Count; $index++) {
        $defaultSuffix = if ($script:TeamsPhoneNumberTypes[$index] -eq 'DirectRouting') { ' [default]' } else { '' }
        Write-Host ("[{0}] {1}{2}" -f ($index + 1), $script:TeamsPhoneNumberTypes[$index], $defaultSuffix)
    }
    Show-ToolkitNavigationOptions -Service Teams -BackLabel 'Cancel'

    while ($true) {
        $selectionText = (Read-Host 'Selection [1]').Trim()
        if (-not $selectionText) { $selectionText = '1' }
        if ($selectionText -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
        $selection = 0
        if ([int]::TryParse($selectionText, [ref]$selection)) {
            if ($selection -eq 0) { return '' }
            if ($selection -ge 1 -and $selection -le $script:TeamsPhoneNumberTypes.Count) {
                return $script:TeamsPhoneNumberTypes[$selection - 1]
            }
        }
        Write-Warning 'Enter one of the displayed phone-number type options.'
    }
}
function Test-TeamsPhoneNumberAvailableForTarget {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][string]$PhoneNumber,
        [string]$PhoneNumberType,
        [switch]$RejectAlreadyAssigned
    )

    $existingAssignments = @(Invoke-ReadWithRetry -Operation ("Phone-number availability check for {0}" -f $PhoneNumber) -ScriptBlock {
        Get-CsPhoneNumberAssignment -TelephoneNumber $PhoneNumber -ErrorAction Stop
    })
    foreach ($assignment in $existingAssignments) {
        if ($null -eq $assignment) { continue }
        $record = Get-TeamsPhoneAssignmentRecord $assignment
        $assignedTarget = $record.AssignedTarget
        if (-not $assignedTarget) { continue }
        if ($record.PhoneNumber -and $record.PhoneNumber -ine $PhoneNumber) { continue }
        if (-not (Test-TeamsPhoneAssignedTarget $Target $assignedTarget)) {
            throw ("Phone number {0} is already assigned to {1}." -f $PhoneNumber, $assignedTarget)
        }
        if ($PhoneNumberType -and ($record.Category -ine 'Primary' -or $record.NumberType -ine $PhoneNumberType)) {
            throw ("The number is already assigned with category '{0}' and type '{1}'. Review the assignment before continuing." -f $record.Category, $record.NumberType)
        }
        if ($RejectAlreadyAssigned) { throw 'The exact number and target reads disagree about a current assignment. Recheck the user before submitting another write.' }
    }
    return $true
}
function Assert-TeamsPhoneCloudManaged {
    param($User)
    $onPremLineUri = ConvertTo-PlainString (Get-SafeProperty $User 'OnPremLineUri')
    if ($onPremLineUri) {
        throw ("The user has an on-premises-synchronised phone value ({0}). Change it at its source; no Teams phone write was attempted." -f $onPremLineUri)
    }
}
function Set-TeamsPhoneNumberSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][string]$PhoneNumber,
        [Parameter(Mandatory = $true)][ValidateSet('DirectRouting', 'CallingPlan', 'OperatorConnect')][string]$PhoneNumberType,
        [switch]$SkipConfirmation,
        [string]$Details = '',
        [switch]$DeferAudit
    )

    $user = Get-LiveTeamsSelectedUser $Target
    Assert-TeamsPhoneCloudManaged $user

    $PhoneNumber = (ConvertTo-TeamsPhoneNumberSearchValue $PhoneNumber).ToLowerInvariant()
    $phoneAssignments = @(Invoke-ReadWithRetry -Operation ("Read current Teams phone-number assignments for {0}" -f $Target.Identity) -ScriptBlock {
        Get-CsPhoneNumberAssignment -AssignedPstnTargetId $Target.Identity -ErrorAction Stop
    })
    $current = Get-TeamsPrimaryPhoneState $Target $PhoneNumber $PhoneNumberType $phoneAssignments
    $requested = "$PhoneNumber|$PhoneNumberType|Primary"
    if ($current.Status -cnotin @('Match', 'Different')) { throw $current.Reason }

    Write-Host ''
    Write-Host 'Teams primary phone-number change' -ForegroundColor Cyan
    [pscustomobject][ordered]@{
        User                  = $Target.Identity
        CurrentPhoneNumbers   = @($current.Records | ForEach-Object { '{0} ({1}, {2})' -f $_.RawNumber, $_.NumberType, $_.Category }) -join ', '
        RequestedPhoneNumber  = $PhoneNumber
        PhoneNumberType       = $PhoneNumberType
        AssignmentCategory    = 'Primary'
    } | Format-List | Out-Host

    if ($current.Status -ne 'Match' -and -not $SkipConfirmation -and -not (Confirm-Action -Prompt 'Assign this Teams primary phone number?' -Default Yes)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return (New-TeamsChangeOutcome 'PrimaryPhoneNumber' $current.State $requested $current.State $null 'Cancelled' 'Operator declined.')
    }

    $writeIdentity = if (Test-ToolkitGuid $Target.ObjectId) { $Target.ObjectId } else { $Target.Identity }
    if ($current.Status -ceq 'Different') {
        # The interactive confirmation can outlive the selected identity or its source of authority.
        if (-not $SkipConfirmation) { Assert-TeamsPhoneCloudManaged (Get-LiveTeamsSelectedUser $Target) }
        # Do not put this pre-write check inside the write executor: a failure here is a definite preflight failure.
        Test-TeamsPhoneNumberAvailableForTarget -Target $Target -PhoneNumber $PhoneNumber -PhoneNumberType $PhoneNumberType -RejectAlreadyAssigned | Out-Null
    }
    return (Invoke-TeamsVerifiedStep -Target $Target -Action 'SetTeamsPhoneNumber' -Step 'PrimaryPhoneNumber' `
        -InitialObservation $current -Requested $requested -Details $Details -DeferAudit:$DeferAudit `
        -ReadState {
            $assignments = @(Get-CsPhoneNumberAssignment -AssignedPstnTargetId $Target.Identity -ErrorAction Stop)
            Get-TeamsPrimaryPhoneState $Target $PhoneNumber $PhoneNumberType $assignments
        } -WriteAction {
            # AssignmentCategory is for non-primary lines. Use the documented Primary default.
            Set-CsPhoneNumberAssignment -Identity $writeIdentity -PhoneNumber $PhoneNumber -PhoneNumberType $PhoneNumberType -ErrorAction Stop
        })
}
function Invoke-TeamsPhoneOnlyWizard {
    param([Parameter(Mandatory = $true)]$Target)

    $phoneNumber = Read-TeamsPhoneNumber
    if (-not $phoneNumber) { return }
    $phoneNumberType = Select-TeamsPhoneNumberType
    if (-not $phoneNumberType) { return }
    Set-TeamsPhoneNumberSafe -Target $Target -PhoneNumber $phoneNumber -PhoneNumberType $phoneNumberType | Out-Null
}
function Select-TeamsPhoneAssignmentForRemoval {
    param([Parameter(Mandatory = $true)]$Target)

    $configuration = Get-TeamsUserConfiguration -Target $Target
    if ($configuration.OnPremLineUri) {
        throw ("The user has an on-premises-synchronised phone value ({0}). Remove or change it in the authoritative on-premises directory and allow it to synchronise to Microsoft 365." -f $configuration.OnPremLineUri)
    }

    $assignments = @(Invoke-ReadWithRetry -Operation ("Teams phone-number removal pre-check for {0}" -f $Target.Identity) -ScriptBlock {
        Get-CsPhoneNumberAssignment -AssignedPstnTargetId $Target.Identity -ErrorAction Stop
    } | Where-Object {
        ConvertTo-PlainString (Get-SafeProperty $_ 'TelephoneNumber')
    })
    if ($assignments.Count -eq 0) {
        Write-Host ("No Teams phone-number assignment was found for {0}. No change was made." -f $Target.Identity) -ForegroundColor Yellow
        return $null
    }
    if ($assignments.Count -eq 1) {
        return $assignments[0]
    }

    Write-Host ''
    Write-Host 'Select the exact Teams phone-number assignment to remove' -ForegroundColor Cyan
    for ($index = 0; $index -lt $assignments.Count; $index++) {
        $number = ConvertTo-PlainString (Get-SafeProperty $assignments[$index] 'TelephoneNumber')
        $type = ConvertTo-PlainString (Get-SafeProperty $assignments[$index] 'NumberType')
        $category = ConvertTo-PlainString (Get-SafeProperty $assignments[$index] 'AssignmentCategory')
        $details = @(@($type, $category) | Where-Object { $_ }) -join ', '
        Write-Host ("[{0}] {1} ({2})" -f ($index + 1), $number, $details)
    }
    Show-ToolkitNavigationOptions -Service Teams -BackLabel 'Cancel'

    while ($true) {
        $selectionText = (Read-Host 'Selection').Trim()
        if ($selectionText -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
        $selection = 0
        if ([int]::TryParse($selectionText, [ref]$selection)) {
            if ($selection -eq 0) { return $null }
            if ($selection -ge 1 -and $selection -le $assignments.Count) {
                return $assignments[$selection - 1]
            }
        }
        Write-Warning 'Enter one of the displayed phone-number assignment options.'
    }
}
function Remove-TeamsPhoneNumberSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$Assignment
    )

    $phoneNumber = ConvertTo-PlainString (Get-SafeProperty $Assignment 'TelephoneNumber')
    $phoneNumberType = ConvertTo-PlainString (Get-SafeProperty $Assignment 'NumberType')
    $assignmentCategory = ConvertTo-PlainString (Get-SafeProperty $Assignment 'AssignmentCategory')
    if (-not $phoneNumber -or -not $phoneNumberType) {
        throw 'The selected Teams phone-number assignment does not contain both a telephone number and number type.'
    }

    Write-Host ''
    Write-Host 'Remove Teams phone-number assignment' -ForegroundColor Cyan
    [pscustomobject][ordered]@{
        User               = $Target.Identity
        PhoneNumber        = $phoneNumber
        PhoneNumberType    = $phoneNumberType
        AssignmentCategory = if ($assignmentCategory) { $assignmentCategory } else { 'Not returned by Teams' }
        ResultingState     = 'Phone number unassigned; EnterpriseVoiceEnabled becomes False'
        UnchangedSettings  = 'Tenant dial plan, voice-routing policy, and SBA policy'
    } | Format-List | Out-Host
    Write-Host 'The phone number remains available in the tenant for future reassignment.' -ForegroundColor Yellow

    if (-not (Confirm-Action -Prompt 'Remove this Teams phone-number assignment?' -Default No)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return $false
    }

    $correlationId = [guid]::NewGuid().ToString()
    $writeCompleted = $false
    $parameterStyle = ''
    try {
        $removeCommand = Get-Command -Name 'Remove-CsPhoneNumberAssignment' -ErrorAction Stop | Select-Object -First 1
        $numberParameterName = if ($removeCommand.Parameters.ContainsKey('TelephoneNumber')) {
            'TelephoneNumber'
        }
        elseif ($removeCommand.Parameters.ContainsKey('PhoneNumber')) {
            'PhoneNumber'
        }
        else {
            ''
        }
        $typeParameterName = if ($removeCommand.Parameters.ContainsKey('NumberType')) {
            'NumberType'
        }
        elseif ($removeCommand.Parameters.ContainsKey('PhoneNumberType')) {
            'PhoneNumberType'
        }
        else {
            ''
        }
        if (-not $numberParameterName -or -not $typeParameterName) {
            $availableParameters = @($removeCommand.Parameters.Keys | Sort-Object) -join ', '
            throw ("The installed MicrosoftTeams module cannot remove one exact phone-number assignment. Available Remove-CsPhoneNumberAssignment parameters: {0}. Update the module with Update-Module MicrosoftTeams." -f $availableParameters)
        }

        $removeParameters = @{
            Identity = $Target.Identity
        }
        $removeParameters[$numberParameterName] = $phoneNumber
        $removeParameters[$typeParameterName] = $phoneNumberType
        if ($removeCommand.Parameters.ContainsKey('ErrorAction')) {
            $removeParameters['ErrorAction'] = 'Stop'
        }
        $parameterStyle = '{0}/{1}' -f $numberParameterName, $typeParameterName
        Write-Host ("Using the installed Teams cmdlet parameter set: -{0} / -{1}" -f $numberParameterName, $typeParameterName) -ForegroundColor DarkCyan

        $removeResult = @(& $removeCommand @removeParameters)
        if ($removeResult.Count -gt 0) {
            $resultDetails = @($removeResult | ForEach-Object {
                $code = ConvertTo-PlainString (Get-SafeProperty $_ 'Code')
                $message = ConvertTo-PlainString (Get-SafeProperty $_ 'Message')
                if ($code -or $message) { ('{0}: {1}' -f $code, $message).Trim(': ') }
                else { ConvertTo-PlainString $_ }
            } | Where-Object { $_ }) -join '; '
            if (-not $resultDetails) { $resultDetails = 'Teams returned an unsuccessful removal result.' }
            throw $resultDetails
        }
        $writeCompleted = $true

        $verified = $false
        for ($check = 1; $check -le 6; $check++) {
            $remainingAssignments = @(Get-CsPhoneNumberAssignment -AssignedPstnTargetId $Target.Identity -ErrorAction Stop)
            $exactAssignmentStillPresent = @($remainingAssignments | Where-Object {
                (ConvertTo-PlainString (Get-SafeProperty $_ 'TelephoneNumber')) -eq $phoneNumber -and
                (ConvertTo-PlainString (Get-SafeProperty $_ 'NumberType')) -eq $phoneNumberType
            }).Count -gt 0
            if (-not $exactAssignmentStillPresent) {
                $verified = $true
                break
            }
            if ($check -lt 6) { Start-Sleep -Seconds 5 }
        }

        if ($verified) {
            Write-Host 'Teams phone-number removal completed and verified.' -ForegroundColor Green
            Write-Host 'The location voice-policy assignments were not changed.' -ForegroundColor Green
        }
        else {
            Write-Warning 'The removal request completed, but Teams still reports the assignment. It may still be propagating.'
        }
        Write-AuditRecord -Action 'RemoveTeamsPhoneNumber' -Target $Target -Permission 'PrimaryPhoneNumber' -PreviousState ("{0}|{1}" -f $phoneNumber, $phoneNumberType) -RequestedState 'Unassigned' -Result $(if ($verified) { 'Success' } else { 'PendingPropagation' }) -Verified $verified -CorrelationId $correlationId -Details ("AssignmentCategory={0};VoicePoliciesChanged=False;ParameterStyle={1}" -f $assignmentCategory, $parameterStyle)
        return $true
    }
    catch {
        $message = Get-ExceptionText $_
        Write-AuditRecord -Action 'RemoveTeamsPhoneNumber' -Target $Target -Permission 'PrimaryPhoneNumber' -PreviousState ("{0}|{1}" -f $phoneNumber, $phoneNumberType) -RequestedState 'Unassigned' -Result $(if ($writeCompleted) { 'VerificationFailed' } else { 'Failed' }) -Verified $false -CorrelationId $correlationId -ErrorMessage $message -Details ("AssignmentCategory={0};VoicePoliciesChanged=False;ParameterStyle={1}" -f $assignmentCategory, $parameterStyle)
        throw
    }
}
function Invoke-TeamsPhoneRemovalWizard {
    param([Parameter(Mandatory = $true)]$Target)

    $assignment = Select-TeamsPhoneAssignmentForRemoval -Target $Target
    if ($null -eq $assignment) { return }
    Remove-TeamsPhoneNumberSafe -Target $Target -Assignment $assignment | Out-Null
}
function Invoke-TeamsVoiceBundleWizard {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [switch]$IncludePhone
    )

    $phoneNumber = ''
    $phoneNumberType = ''
    if ($IncludePhone) {
        $phoneNumber = Read-TeamsPhoneNumber
        if (-not $phoneNumber) { return }
        $phoneNumberType = Select-TeamsPhoneNumberType
        if (-not $phoneNumberType) { return }
    }

    if ($QuickLookup) {
        if (-not (Initialize-TeamsPolicyDirectory)) { return }
    }
    else { Reload-TeamsPolicyDirectory | Out-Null }
    $dialPlan = Select-TeamsVoicePolicy -Label 'Tenant dial plan' -Policies $script:TeamsPolicyCache.TenantDialPlans
    if ($null -eq $dialPlan) { return }
    $voiceRouting = Select-TeamsVoicePolicy -Label 'Online voice routing policy' -Policies $script:TeamsPolicyCache.VoiceRoutingPolicies
    if ($null -eq $voiceRouting) { return }
    $sba = Select-TeamsVoicePolicy -Label 'Survivable Branch Appliance policy' -Policies $script:TeamsPolicyCache.SbaPolicies
    if ($null -eq $sba) { return }
    if (-not ($dialPlan -or $voiceRouting -or $sba)) {
        Write-Host 'No voice policies selected. No changes were made. Use the phone-only option to assign just a number.'
        return
    }
    $bundle = [pscustomobject]@{
        Site               = ''
        VoiceRouteType     = ''
        TenantDialPlan     = $dialPlan
        VoiceRoutingPolicy = $voiceRouting
        SbaPolicy          = $sba
    }

    if (-not (Test-LiveTeamsVoicePolicyBundle -Bundle $bundle)) {
        return
    }
    if ($IncludePhone) {
        $configuration = Get-TeamsUserConfiguration -Target $Target
        if ($configuration.PhoneStatus -ne 'Complete') { throw ('Current phone assignments are unavailable: ' + $configuration.PhoneReason) }
        if ($configuration.OnPremLineUri) {
            throw ("The user has an on-premises-synchronised phone value ({0}); no changes were made." -f $configuration.OnPremLineUri)
        }
        $phoneNumber = $phoneNumber.ToLowerInvariant()
        $phoneState = Get-TeamsPrimaryPhoneState $Target $phoneNumber $phoneNumberType $configuration.PhoneAssignments
        if ($phoneState.Status -cnotin @('Match', 'Different')) { throw $phoneState.Reason }
        Test-TeamsPhoneNumberAvailableForTarget -Target $Target -PhoneNumber $phoneNumber -PhoneNumberType $phoneNumberType `
            -RejectAlreadyAssigned:($phoneState.Status -ceq 'Different') | Out-Null
    }

    Write-Host ''
    Write-Host 'Complete Teams voice request' -ForegroundColor Cyan
    [pscustomobject][ordered]@{
        User               = $Target.Identity
        PhoneNumber        = if ($IncludePhone) { $phoneNumber } else { 'No phone-number change' }
        PhoneNumberType    = if ($IncludePhone) { $phoneNumberType } else { '' }
        CurrentPhoneCategories = $(if ($IncludePhone) { @($phoneState.Records | ForEach-Object { '{0} ({1})' -f $_.RawNumber, $_.Category }) -join ', ' })
        TenantDialPlan     = if ($dialPlan) { $dialPlan } else { 'No change' }
        VoiceRoutingPolicy = if ($voiceRouting) { $voiceRouting } else { 'No change' }
        SbaPolicy          = if ($sba) { $sba } else { 'No change' }
    } | Format-List | Out-Host

    if (-not (Confirm-Action -Prompt 'Apply this Teams voice request?' -Default No)) {
        Write-Host 'Cancelled.' -ForegroundColor Yellow
        return
    }

    if ($IncludePhone) {
        $phoneOutcome = Set-TeamsPhoneNumberSafe -Target $Target -PhoneNumber $phoneNumber -PhoneNumberType $phoneNumberType -SkipConfirmation
        if ($phoneOutcome.Result -notin @('Success', 'SuccessAfterVerification', 'NoChange', 'PendingPropagation')) {
            Write-Warning 'The voice-policy assignments were not attempted.'
            return
        }
    }
    Set-TeamsVoicePolicyBundleSafe -Target $Target -Bundle $bundle -SkipConfirmation -SkipLiveValidation | Out-Null
}
function Invoke-TeamsVoiceMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTeamsUserBanner -Target $Target
        Write-Host ''
        Write-Host 'Teams phone and voice administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host '[1] View current phone and voice configuration'
        Write-Host '[2] Assign or change primary phone number only'
        Write-Host '[3] Remove a Teams phone-number assignment'
        Write-Host '[4] Choose and assign tenant voice policies'
        Write-Host '[5] Assign phone number and choose tenant voice policies'
        Show-ToolkitNavigationOptions -Service Teams
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Show-TeamsUserConfiguration -Target $Target }
            '2' { Invoke-TeamsPhoneOnlyWizard -Target $Target }
            '3' { Invoke-TeamsPhoneRemovalWizard -Target $Target }
            '4' { Invoke-TeamsVoiceBundleWizard -Target $Target }
            '5' { Invoke-TeamsVoiceBundleWizard -Target $Target -IncludePhone }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination TeamsHome }
            default { Write-Warning 'Enter a number from 0 through 5.' }
        }
    }
}
function New-TeamsTargetFromOnlineUser {
    param(
        [Parameter(Mandatory = $true)]$User,
        [Parameter(Mandatory = $true)][string]$RequestedIdentity
    )

    $upn = ConvertTo-PlainString (Get-SafeProperty $User 'UserPrincipalName')
    if (-not $upn) { $upn = $RequestedIdentity }
    return [pscustomobject]@{
        DisplayName = ConvertTo-PlainString (Get-SafeProperty $User 'DisplayName')
        Identity    = $upn
        ObjectId    = Get-TeamsOnlineUserObjectId -User $User
        Type        = 'TeamsUser'
        SearchText  = $RequestedIdentity
        Raw         = $User
    }
}
function Read-BulkCsvPath {
    param([Parameter(Mandatory = $true)][string]$Purpose)

    while ($true) {
        $path = (Read-Host ("CSV path for {0} (0 to cancel)" -f $Purpose)).Trim().Trim('"')
        if ($path -eq '00') { Invoke-ToolkitNavigation -Destination TeamsHome }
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
function Read-TeamsCsvPath {
    param([Parameter(Mandatory = $true)][string]$Purpose)

    return Read-BulkCsvPath -Purpose $Purpose
}
function Get-TeamsMeetingPolicyByInputName {
    param([Parameter(Mandatory = $true)][AllowEmptyString()][string]$InputName)

    $trimmed = $InputName.Trim()
    if (-not $trimmed) { return $null }
    $trimmed = ConvertTo-TeamsPolicyName $trimmed
    if ($trimmed -match '^(?i:Global|Global / Org-wide default)$') {
        return [pscustomobject]@{
            Name           = 'Global'
            GrantName      = $null
            Classification = 'Approved tenant policy'
        }
    }

    $match = @($script:TeamsPolicyCache.MeetingPolicies | Where-Object {
        (ConvertTo-TeamsPolicyName $_) -eq $trimmed
    }) | Select-Object -First 1
    if (-not $match) { return $null }

    return [pscustomobject]@{
        Name           = ConvertTo-TeamsPolicyName $match
        GrantName      = ConvertTo-TeamsPolicyName $match
        Classification = Get-TeamsMeetingPolicyClassification -PolicyName (ConvertTo-TeamsPolicyName $match)
    }
}
function Export-TeamsBulkRows {
    param(
        [Parameter(Mandatory = $true)]$Rows,
        [Parameter(Mandatory = $true)][string]$Prefix
    )

    $path = Get-ToolkitExportPath $Prefix
    $Rows | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    Write-Host ("CSV created: {0}" -f $path) -ForegroundColor Green
    return $path
}
function Invoke-BulkTeamsMeetingPolicyAssignment {
    $csvPath = Read-TeamsCsvPath -Purpose 'bulk Teams meeting-policy assignment'
    if (-not $csvPath) { return }

    $rows = @(Import-Csv -LiteralPath $csvPath)
    if ($rows.Count -eq 0) {
        Write-Warning 'The CSV contains no data rows.'
        return
    }

    $requiredColumns = @('UserPrincipalName', 'TeamsMeetingPolicy')
    foreach ($column in $requiredColumns) {
        if (-not $rows[0].PSObject.Properties[$column]) {
            throw ("The CSV is missing required column '{0}'. Expected: UserPrincipalName,TeamsMeetingPolicy" -f $column)
        }
    }

    Reload-TeamsPolicyDirectory | Out-Null
    Write-Host ("Validating {0} bulk meeting-policy row(s) before any writes..." -f $rows.Count) -ForegroundColor Cyan
    $preflight = New-Object System.Collections.Generic.List[object]
    $seenUsers = @{}
    $rowNumber = 1
    foreach ($row in $rows) {
        $rowNumber++
        $upn = (ConvertTo-PlainString (Get-SafeProperty $row 'UserPrincipalName')).Trim()
        $policyInput = (ConvertTo-PlainString (Get-SafeProperty $row 'TeamsMeetingPolicy')).Trim()
        $status = 'Ready'
        $message = ''
        $target = $null
        $policy = $null
        $current = $null
        $effective = $null

        if (-not $upn -or $upn -notmatch '^[^@\s]+@[^@\s]+$') {
            $status = 'Failed'
            $message = 'Missing or invalid UserPrincipalName.'
        }
        elseif ($seenUsers.ContainsKey($upn.ToLowerInvariant())) {
            $status = 'Failed'
            $message = 'Duplicate user row.'
        }
        else {
            $seenUsers[$upn.ToLowerInvariant()] = $true
        }

        if ($status -eq 'Ready') {
            $policy = Get-TeamsMeetingPolicyByInputName -InputName $policyInput
            if (-not $policy) {
                $status = 'Failed'
                $message = 'Meeting policy was not found in the live tenant directory.'
            }
            elseif ($policy.Classification -ne 'Approved tenant policy') {
                $status = 'Failed'
                $message = 'Bulk assignment blocks deprecated or unclassified policies.'
            }
        }

        if ($status -eq 'Ready') {
            try {
                $onlineUser = Invoke-ReadWithRetry -Operation 'Read direct meeting policy' -ScriptBlock { Get-CsOnlineUser -Identity $upn -ErrorAction Stop }
                $target = New-TeamsTargetFromOnlineUser -User $onlineUser -RequestedIdentity $upn
                $current = Get-TeamsDirectPolicyValue $onlineUser 'TeamsMeetingPolicy'
                $effective = Get-TeamsPolicyAssignmentSummary -Identity $target.Identity -PolicyType 'TeamsMeetingPolicy'
            }
            catch {
                $status = 'Failed'
                $message = Get-ExceptionText $_
            }
        }

        $preflight.Add([pscustomobject]@{
            RowNumber         = $rowNumber
            UserPrincipalName = $upn
            RequestedPolicy   = $policyInput
            CurrentDirect     = if ($null -eq $current) { 'Unavailable' } elseif ($current) { $current } else { 'None (no direct assignment)' }
            CurrentEffective  = Get-SafeProperty $effective 'PolicyName'
            CurrentSource     = Get-SafeProperty $effective 'Source'
            PlannedChange     = $(if ($status -eq 'Ready') {
                if ($current -eq (ConvertTo-TeamsDirectPolicyName $policy.GrantName)) { 'NoChange' }
                elseif (-not $policy.GrantName) { 'Clear direct (group inheritance may still apply)' }
                else { 'Assign direct' }
            })
            Previous          = $current
            Status            = $status
            Message           = $message
            Target            = $target
            Policy            = $policy
        })
    }

    $preflightColumns = @('UserPrincipalName','RequestedPolicy','CurrentDirect','Status','Message','RowNumber','CurrentEffective','CurrentSource','PlannedChange')
    $preflightPath = Export-TeamsBulkRows -Rows @($preflight | Select-Object -Property $preflightColumns) -Prefix 'TeamsMeetingPolicy-BulkPreflight'
    if ($BulkPreviewOnly) {
        Write-Host "Preview only. No tenant changes were made. Review: $preflightPath"
        return
    }
    $preflight | Select-Object -Property $preflightColumns | Format-Table -AutoSize | Out-Host
    $failedRows = @($preflight | Where-Object { $_.Status -ne 'Ready' })
    if ($failedRows.Count -gt 0) {
        Write-Host ("No changes were made because {0} row(s) failed mandatory preflight validation. Review {1}." -f $failedRows.Count, $preflightPath) -ForegroundColor Red
        return
    }

    if (-not (Confirm-Action -Prompt ("Apply {0} bulk Teams meeting-policy assignment(s)?" -f $preflight.Count) -Default No)) {
        Write-Host 'Cancelled. No changes were made.' -ForegroundColor Yellow
        return
    }

    $stopOnFirstError = Confirm-Action -Prompt 'Stop on the first execution failure?' -Default Yes
    $batch = New-ToolkitBatch
    if (-not $batch) { return }
    $results = New-Object System.Collections.Generic.List[object]
    $stopped = $false
    foreach ($item in $preflight) {
        $target = $item.Target
        $policy = $item.Policy
        $requested = ConvertTo-TeamsDirectPolicyName $policy.GrantName
        if ($stopped) {
            $outcome = New-TeamsChangeOutcome 'TeamsMeetingPolicy' $item.Previous $requested $null $null 'NotAttempted' 'Stopped after a previous row.'
        }
        else {
            $readPolicy = { Get-TeamsDirectPolicyValue (Get-CsOnlineUser -Identity $target.Identity -ErrorAction Stop) 'TeamsMeetingPolicy' }
            try {
                $previous = Invoke-ReadWithRetry -Operation 'Recheck direct meeting policy before apply' -ScriptBlock $readPolicy
                $outcome = Invoke-TeamsVerifiedStep -Target $target -Action 'BulkTeamsMeetingPolicyAssignment' -Step 'TeamsMeetingPolicy' `
                    -Previous $previous -Requested $requested -MaximumChecks 3 -ReadState $readPolicy -DeferAudit `
                    -WriteAction { Grant-CsTeamsMeetingPolicy -Identity $target.Identity -PolicyName $policy.GrantName -ErrorAction Stop }
            }
            catch { $outcome = New-TeamsChangeOutcome 'TeamsMeetingPolicy' $item.Previous $requested $null $false 'Failed' (Get-ExceptionText $_) }
        }
        Add-ToolkitBatchStep -Batch $batch -RowNumber $item.RowNumber -Operation 'TeamsMeetingPolicy' -Step $outcome.Step `
            -Target $target -Outcome $outcome -AuditAction 'BulkTeamsMeetingPolicyAssignment'
        $results.Add([pscustomobject][ordered]@{
            UserPrincipalName = $target.Identity
            RequestedPolicy   = if ($requested) { $requested } else { 'None (clear direct)' }
            Result = $outcome.Result; Verified = $outcome.Verified; Message = Protect-EvidenceError $outcome.Reason
            CorrelationId = $outcome.CorrelationId; RowNumber = $item.RowNumber; BatchId = $batch.Id
        })
        if ($stopOnFirstError -and $outcome.Result -in @('Failed', 'VerificationFailed')) { $stopped = $true }
    }

    Export-ToolkitBatch $batch
    $resultPath = Export-TeamsBulkRows -Rows $results -Prefix 'TeamsMeetingPolicy-BulkResults'
    $results | Format-Table -AutoSize | Out-Host
    $results | Group-Object Result | Format-Table Name,Count -AutoSize | Out-Host
    Write-Host ("Bulk meeting-policy processing finished. Results: {0}" -f $resultPath) -ForegroundColor Green
}
function Invoke-BulkTeamsVoiceAssignment {
    if ($script:TeamsVoicePolicyMap.Count -eq 0) {
        Write-Warning 'Bulk voice assignments require a tenant policy map supplied with -VoicePolicyMapPath.'
        return
    }

    $csvPath = Read-TeamsCsvPath -Purpose 'bulk Teams voice assignment'
    if (-not $csvPath) { return }

    $rows = @(Import-Csv -LiteralPath $csvPath)
    if ($rows.Count -eq 0) {
        Write-Warning 'The CSV contains no data rows.'
        return
    }

    foreach ($column in @('UserPrincipalName', 'Site', 'VoiceRouteType')) {
        if (-not $rows[0].PSObject.Properties[$column]) {
            throw ("The CSV is missing required column '{0}'. Expected at least: UserPrincipalName,Site,VoiceRouteType" -f $column)
        }
    }

    Reload-TeamsPolicyDirectory | Out-Null
    Write-Host ("Validating {0} bulk Teams voice row(s) before any writes..." -f $rows.Count) -ForegroundColor Cyan
    Write-Host 'PhoneNumber is optional. When blank, only the three-policy location bundle is applied.'
    $preflight = New-Object System.Collections.Generic.List[object]
    $seenUsers = @{}
    $numberRows = @{}
    for ($index = 0; $index -lt $rows.Count; $index++) {
        $number = (ConvertTo-PlainString (Get-SafeProperty $rows[$index] 'PhoneNumber')).Trim().ToLowerInvariant()
        if (-not $number) { continue }
        if (-not $numberRows.ContainsKey($number)) { $numberRows[$number] = New-Object System.Collections.Generic.List[int] }
        $numberRows[$number].Add($index + 2)
    }
    $rowNumber = 1
    foreach ($row in $rows) {
        $rowNumber++
        $upn = (ConvertTo-PlainString (Get-SafeProperty $row 'UserPrincipalName')).Trim()
        $site = (ConvertTo-PlainString (Get-SafeProperty $row 'Site')).Trim().ToUpperInvariant()
        $routeInput = (ConvertTo-PlainString (Get-SafeProperty $row 'VoiceRouteType')).Trim()
        $routeType = $script:TeamsVoiceRouteTypes | Where-Object { $_ -eq $routeInput } | Select-Object -First 1
        $phoneNumber = (ConvertTo-PlainString (Get-SafeProperty $row 'PhoneNumber')).Trim().ToLowerInvariant()
        $phoneType = (ConvertTo-PlainString (Get-SafeProperty $row 'PhoneNumberType')).Trim()
        if (-not $phoneType) { $phoneType = 'DirectRouting' }
        $status = 'Ready'
        $message = ''
        $target = $null
        $bundle = $null
        $phoneState = $null

        if (-not $upn -or $upn -notmatch '^[^@\s]+@[^@\s]+$') {
            $status = 'Failed'; $message = 'Missing or invalid UserPrincipalName.'
        }
        elseif ($seenUsers.ContainsKey($upn.ToLowerInvariant())) {
            $status = 'Failed'; $message = 'Duplicate user row.'
        }
        else {
            $seenUsers[$upn.ToLowerInvariant()] = $true
        }

        if ($status -eq 'Ready' -and -not $script:TeamsVoicePolicyMap.ContainsKey($site)) {
            $status = 'Failed'; $message = 'Invalid Site.'
        }
        if ($status -eq 'Ready' -and -not $routeType) {
            $status = 'Failed'; $message = 'Invalid VoiceRouteType. Use Local, Mobile, International, or National.'
        }
        if ($status -eq 'Ready' -and $phoneNumber -and $phoneNumber -notmatch '^\+[1-9][0-9]{6,14}(;ext=[0-9]{1,10})?$') {
            $status = 'Failed'; $message = 'PhoneNumber must use E.164 format.'
        }
        if ($status -eq 'Ready' -and $phoneNumber -and $script:TeamsPhoneNumberTypes -notcontains $phoneType) {
            $status = 'Failed'; $message = 'Invalid PhoneNumberType.'
        }
        if ($phoneNumber -and $numberRows[$phoneNumber].Count -gt 1) {
            $status = 'Failed'
            $message = ("{0} Duplicate phone number on CSV rows {1}." -f $message, ($numberRows[$phoneNumber] -join ', ')).Trim()
        }

        if ($status -eq 'Ready') {
            $bundle = Get-TeamsVoicePolicyBundle -Site $site -VoiceRouteType $routeType
            if ($null -eq $bundle) {
                $status = 'Failed'
                $message = 'No voice policy map entry exists for this site and route.'
            }
            elseif (-not (Test-TeamsPolicyNameInCollection $script:TeamsPolicyCache.TenantDialPlans $bundle.TenantDialPlan) -or
                -not (Test-TeamsPolicyNameInCollection $script:TeamsPolicyCache.VoiceRoutingPolicies $bundle.VoiceRoutingPolicy) -or
                -not (Test-TeamsPolicyNameInCollection $script:TeamsPolicyCache.SbaPolicies $bundle.SbaPolicy)) {
                $status = 'Failed'
                $message = 'One or more mapped location policies do not exist in the live tenant.'
            }
        }

        if ($status -eq 'Ready') {
            try {
                $onlineUsers = @(Get-CsOnlineUser -Identity $upn -ErrorAction Stop | Where-Object { $null -ne $_ })
                if ($onlineUsers.Count -ne 1) { throw 'Teams did not return one live user for the CSV row.' }
                $onlineUser = $onlineUsers[0]
                $target = New-TeamsTargetFromOnlineUser -User $onlineUser -RequestedIdentity $upn
                if ($phoneNumber) {
                    if ((Get-SafeProperty $onlineUser 'UserPrincipalName') -ine $upn) {
                        throw 'Teams user identity mismatch: the phone row did not resolve to the exact CSV UPN.'
                    }
                    Assert-TeamsPhoneCloudManaged $onlineUser
                    $assignments = @(Invoke-ReadWithRetry -Operation 'Read current Teams phone assignments' -ScriptBlock {
                        Get-CsPhoneNumberAssignment -AssignedPstnTargetId $target.Identity -ErrorAction Stop
                    })
                    $phoneState = Get-TeamsPrimaryPhoneState $target $phoneNumber $phoneType $assignments
                    if ($phoneState.Status -cnotin @('Match', 'Different')) { throw $phoneState.Reason }
                    Test-TeamsPhoneNumberAvailableForTarget -Target $target -PhoneNumber $phoneNumber -PhoneNumberType $phoneType `
                        -RejectAlreadyAssigned:($phoneState.Status -ceq 'Different') | Out-Null
                }
            }
            catch {
                $status = 'Failed'
                $message = Get-ExceptionText $_
            }
        }

        $preflight.Add([pscustomobject]@{
            RowNumber         = $rowNumber
            UserPrincipalName = $upn
            PhoneNumber       = $phoneNumber
            PhoneNumberType   = $phoneType
            Site              = $site
            VoiceRouteType    = $routeInput
            CurrentLineUri    = if ($target) { Get-SafeProperty $target.Raw 'LineUri' } else { '' }
            CurrentPhoneCategories = $(if ($phoneState) { @($phoneState.Records | ForEach-Object { '{0} ({1})' -f $_.RawNumber, $_.Category }) -join ', ' })
            PlannedPhone = $(if ($phoneState -and $status -eq 'Ready') { if ($phoneState.Status -ceq 'Match') { 'NoChange' } else { 'Assign Primary' } })
            CurrentDialPlan   = if ($target) { ConvertTo-TeamsPolicyName (Get-SafeProperty $target.Raw 'TenantDialPlan') } else { '' }
            CurrentVoiceRoutingPolicy = if ($target) { ConvertTo-TeamsPolicyName (Get-SafeProperty $target.Raw 'OnlineVoiceRoutingPolicy') } else { '' }
            CurrentSbaPolicy  = if ($target) { ConvertTo-TeamsPolicyName (Get-SafeProperty $target.Raw 'TeamsSurvivableBranchAppliancePolicy') } else { '' }
            TenantDialPlan    = if ($bundle) { $bundle.TenantDialPlan } else { '' }
            VoiceRoutingPolicy = if ($bundle) { $bundle.VoiceRoutingPolicy } else { '' }
            SbaPolicy         = if ($bundle) { $bundle.SbaPolicy } else { '' }
            Status            = $status
            Message           = $message
            Target            = $target
            Bundle            = $bundle
        })
    }

    $reportColumns = @('UserPrincipalName', 'CurrentLineUri', 'PhoneNumber', 'PhoneNumberType', 'Site', 'VoiceRouteType',
        'CurrentDialPlan', 'TenantDialPlan', 'CurrentVoiceRoutingPolicy', 'VoiceRoutingPolicy', 'CurrentSbaPolicy', 'SbaPolicy', 'Status', 'Message',
        'RowNumber', 'CurrentPhoneCategories', 'PlannedPhone')
    $preflightPath = Export-TeamsBulkRows -Rows @($preflight | Select-Object -Property $reportColumns) -Prefix 'TeamsVoice-BulkPreflight'
    if ($BulkPreviewOnly) {
        Write-Host "Preview only. No tenant changes were made. Review: $preflightPath"
        return
    }
    $preflight | Select-Object RowNumber, UserPrincipalName, PhoneNumber, CurrentPhoneCategories, PlannedPhone, Site, VoiceRouteType, TenantDialPlan, VoiceRoutingPolicy, SbaPolicy, Status, Message | Format-Table -AutoSize | Out-Host
    $failedRows = @($preflight | Where-Object { $_.Status -ne 'Ready' })
    if ($failedRows.Count -gt 0) {
        Write-Host ("No changes were made because {0} row(s) failed mandatory preflight validation. Review {1}." -f $failedRows.Count, $preflightPath) -ForegroundColor Red
        return
    }

    if (-not (Confirm-Action -Prompt ("Apply {0} bulk Teams voice assignment(s)?" -f $preflight.Count) -Default No)) {
        Write-Host 'Cancelled. No changes were made.' -ForegroundColor Yellow
        return
    }
    $stopOnFirstError = Confirm-Action -Prompt 'Stop on the first execution failure?' -Default Yes
    $batch = New-ToolkitBatch
    if (-not $batch) { return }

    $results = New-Object System.Collections.Generic.List[object]
    $stopped = $false
    foreach ($item in $preflight) {
        $steps = @()
        $haltRow = $stopped
        if ($item.PhoneNumber) {
            $requestedPhone = "$($item.PhoneNumber)|$($item.PhoneNumberType)|Primary"
            if ($haltRow) { $phone = New-TeamsChangeOutcome 'PrimaryPhoneNumber' $null $requestedPhone $null $null 'NotAttempted' 'Stopped after a previous row.' }
            else {
                try { $phone = Set-TeamsPhoneNumberSafe -Target $item.Target -PhoneNumber $item.PhoneNumber -PhoneNumberType $item.PhoneNumberType -SkipConfirmation -DeferAudit }
                catch { $phone = New-TeamsChangeOutcome 'PrimaryPhoneNumber' $null $requestedPhone $null $false 'Failed' (Get-ExceptionText $_) }
            }
            $steps += $phone
            $haltRow = $haltRow -or $phone.Result -in @('Failed', 'VerificationFailed')
        }
        if ($haltRow) {
            $steps += @(foreach ($planStep in @(Get-TeamsVoicePolicySteps $item.Bundle)) {
                New-TeamsChangeOutcome $planStep.Property $null (ConvertTo-TeamsDirectPolicyName $planStep.Name) $null $null 'NotAttempted' 'Earlier row or step stopped execution.'
            })
        }
        else {
            try { $steps += @(Set-TeamsVoicePolicyBundleSafe -Target $item.Target -Bundle $item.Bundle -SkipConfirmation -SkipLiveValidation -DeferAudit) }
            catch {
                $errorText = Get-ExceptionText $_
                $steps += @(foreach ($planStep in @(Get-TeamsVoicePolicySteps $item.Bundle)) {
                    New-TeamsChangeOutcome $planStep.Property $null (ConvertTo-TeamsDirectPolicyName $planStep.Name) $null $false 'Failed' $errorText
                })
            }
        }
        $rowOutcome = Get-TeamsChangeAggregate -Steps $steps
        foreach ($step in $steps) {
            $auditAction = switch ($step.Step) {
                'PrimaryPhoneNumber' { 'SetTeamsPhoneNumber' }
                'TenantDialPlan' { 'SetTeamsTenantDialPlan' }
                'OnlineVoiceRoutingPolicy' { 'SetTeamsVoiceRoutingPolicy' }
                'TeamsSurvivableBranchAppliancePolicy' { 'SetTeamsSbaPolicy' }
            }
            Add-ToolkitBatchStep -Batch $batch -RowNumber $item.RowNumber -Operation 'TeamsVoice' -Step $step.Step `
                -Target $item.Target -Outcome $step -AuditAction $auditAction
        }
        $results.Add([pscustomobject][ordered]@{
            UserPrincipalName  = $item.UserPrincipalName
            PhoneNumber        = $item.PhoneNumber
            Site               = $item.Site
            VoiceRouteType     = $item.VoiceRouteType
            TenantDialPlan     = $item.TenantDialPlan
            VoiceRoutingPolicy = $item.VoiceRoutingPolicy
            SbaPolicy          = $item.SbaPolicy
            Result             = $rowOutcome.Result
            Verified           = $rowOutcome.Verified
            Message            = @($steps | ForEach-Object { '{0}: {1} {2}' -f $_.Step, $_.Result, (Protect-EvidenceError $_.Reason) }) -join ' | '
            RowNumber          = $item.RowNumber
            BatchId            = $batch.Id
            CorrelationIds     = $steps.CorrelationId -join ';'
        })
        if ($stopOnFirstError -and @($steps | Where-Object { $_.Result -in @('Failed', 'VerificationFailed') }).Count) { $stopped = $true }
    }

    Export-ToolkitBatch $batch
    $resultPath = Export-TeamsBulkRows -Rows $results -Prefix 'TeamsVoice-BulkResults'
    $results | Format-Table -AutoSize | Out-Host
    $results | Group-Object Result | Format-Table Name,Count -AutoSize | Out-Host
    $batchStatus = if (@($results | Where-Object { $_.Result -in @('Failed', 'Partial', 'VerificationFailed', 'NotAttempted') }).Count -gt 0) { 'PartialOrFailed' }
        elseif (@($results | Where-Object Result -eq 'PendingPropagation').Count -gt 0) { 'PendingPropagation' }
        else { 'Success' }
    try {
        Write-AuditRecord -Action 'BulkTeamsVoiceAssignment' -Target ([pscustomobject]@{ Type = 'BulkCsv'; DisplayName = 'Teams voice CSV' }) `
            -Result $batchStatus -Verified ($batchStatus -eq 'Success') -Details "BatchId=$($batch.Id);Rows=$($results.Count)"
    }
    catch { Write-Warning ('Audit append failed; the tenant outcome is unchanged: ' + (Protect-EvidenceError (Get-ExceptionText $_))) }
    Write-Host ("Bulk Teams voice processing finished. Results: {0}" -f $resultPath) -ForegroundColor Green
}
function Export-TeamsMeetingPolicyAssignments {
    Write-Host ''
    Write-Host 'Teams meeting-policy assignment export' -ForegroundColor Cyan
    Write-Warning 'Get-CsUserPolicyAssignment supports one user at a time. Including effective policy sources can therefore take a long time in a large tenant.'
    $includeEffective = Confirm-Action -Prompt 'Include effective meeting-policy and assignment-source lookups?' -Default No

    Write-Host 'Loading Teams users...' -ForegroundColor Cyan
    $users = @(Invoke-ReadWithRetry -Operation 'Teams user directory read for meeting-policy export' -ScriptBlock {
        Get-CompleteTeamsUserDirectory
    })
    Write-Host ("Loaded {0} Teams user(s)." -f $users.Count) -ForegroundColor Green

    $results = New-Object System.Collections.Generic.List[object]
    $index = 0
    foreach ($user in $users) {
        $index++
        $upn = ConvertTo-PlainString (Get-SafeProperty $user 'UserPrincipalName')
        $direct = ConvertTo-TeamsPolicyName (Get-SafeProperty $user 'TeamsMeetingPolicy')
        $effective = ''
        $source = ''

        if ($includeEffective -and $upn) {
            $summary = Get-TeamsPolicyAssignmentSummary -Identity $upn -PolicyType 'TeamsMeetingPolicy'
            $effective = $summary.PolicyName
            $source = $summary.Source
            if (($index % 100) -eq 0) {
                Write-Host ("Effective-policy progress: {0}/{1}" -f $index, $users.Count) -ForegroundColor DarkCyan
            }
        }

        $results.Add([pscustomobject]@{
            DisplayName          = ConvertTo-PlainString (Get-SafeProperty $user 'DisplayName')
            UserPrincipalName    = $upn
            ObjectId             = ConvertTo-PlainString (Get-SafeProperty $user 'ObjectId')
            DirectMeetingPolicy  = if ($direct) { $direct } else { 'None (Global fallback)' }
            EffectiveMeetingPolicy = $effective
            AssignmentSource     = $source
            ExportedAtLocal      = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
            ExportedAtUtc        = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
        })
    }

    $path = Export-TeamsBulkRows -Rows $results -Prefix 'TeamsMeetingPolicy-Assignments'
    Write-AuditRecord -Action 'ExportTeamsMeetingPolicyAssignments' -Target ([pscustomobject]@{ Type = 'TeamsTenant'; DisplayName = 'Teams meeting-policy assignments'; Identity = $script:TeamsTenantId; ObjectId = $script:TeamsTenantId; SearchText = '' }) -Result 'Success' -Verified $true -Details ("Path={0};IncludeEffective={1};Users={2}" -f $path, $includeEffective, $users.Count)
}
function Invoke-TeamsPolicyDirectoryMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'Microsoft Teams policy directory' -ForegroundColor Cyan
        Write-Host '[1] View current policy directory'
        Write-Host '[2] Refresh Teams policy directory'
        Show-ToolkitNavigationOptions -Service Teams
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Show-TeamsPolicyDirectory }
            '2' { Invoke-TeamsCachedDataRefresh -Scope Policies }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination TeamsHome }
            default { Write-Warning 'Enter 0, 1, or 2.' }
        }
    }
}
function Invoke-TeamsUserMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentTeamsUserBanner -Target $Target
        Write-Host ''
        Write-Host 'Teams user administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Configuration'
        Write-Host '[1] View current Teams configuration'
        Write-Host ''
        Write-Host 'Policy and voice management'
        Write-Host '[2] Manage Teams meeting policy'
        Write-Host '[3] Manage Teams phone and voice configuration'
        Write-Host ''
        Write-Host '[4] Select another Teams user'
        Write-Host '[5] Compare with another user'
        Show-ToolkitNavigationOptions -Service Teams
        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Show-TeamsUserConfiguration -Target $Target }
                '2' {
                    $policy = Select-TeamsMeetingPolicy
                    if ($policy) { Set-TeamsMeetingPolicySafe -Target $Target -Policy $policy }
                }
                '3' { Invoke-TeamsVoiceMenu -Target $Target }
                '4' { return 'Another' }
                '5' { Invoke-TeamsUserComparison -Left $Target }
                '0' { return 'Another' }
                '00' { Invoke-ToolkitNavigation -Destination TeamsHome }
                default { Write-Warning 'Enter a number from 0 through 5.' }
            }
        }
        catch { Write-Warning (Get-ExceptionText $_) }
    }
}
function Invoke-TeamsUserSelection {
    while ($true) {
        $target = Read-TeamsUser
        if (-not $target) { return }
        $result = Invoke-TeamsUserMenu -Target $target
        if ($result -eq 'TeamsMenu') { return }
    }
}
function Get-TeamsCacheLoadedLocalText {
    param($Cache)

    $loadedText = ConvertTo-PlainString (Get-SafeProperty -InputObject $Cache -Name 'LoadedAtUtc')
    if (-not $loadedText) { return 'Unknown' }
    try { return ([datetime]::Parse($loadedText)).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz') }
    catch { return 'Unknown' }
}
function Invoke-TeamsCachedDataRefresh {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('Policies', 'Users', 'All')]
        [string]$Scope
    )

    $refreshPolicies = $Scope -in @('Policies', 'All')
    $refreshUsers = $Scope -in @('Users', 'All')
    $oldPolicyCache = $script:TeamsPolicyCache
    $oldUserCache = $script:TeamsUserDirectoryCache
    $oldMeetingCount = @((Get-SafeProperty -InputObject $oldPolicyCache -Name 'MeetingPolicies' -DefaultValue @())).Count
    $oldDialPlanCount = @((Get-SafeProperty -InputObject $oldPolicyCache -Name 'TenantDialPlans' -DefaultValue @())).Count
    $oldVoiceRoutingCount = @((Get-SafeProperty -InputObject $oldPolicyCache -Name 'VoiceRoutingPolicies' -DefaultValue @())).Count
    $oldSbaCount = @((Get-SafeProperty -InputObject $oldPolicyCache -Name 'SbaPolicies' -DefaultValue @())).Count
    $oldUserCount = @((Get-SafeProperty -InputObject $oldUserCache -Name 'Users' -DefaultValue @())).Count
    $oldPolicyLoadedLocal = Get-TeamsCacheLoadedLocalText -Cache $oldPolicyCache
    $oldUserLoadedLocal = Get-TeamsCacheLoadedLocalText -Cache $oldUserCache
    $target = [pscustomobject]@{
        Type = 'TeamsTenant'; DisplayName = 'Microsoft Teams cached data'
        Identity = $script:TeamsTenantId; ObjectId = $script:TeamsTenantId; SearchText = ''
    }

    Write-Host ''
    Write-Host ("Microsoft Teams cached-data refresh: {0}" -f $Scope) -ForegroundColor Cyan
    Write-Host ''
    Write-Host ("Policy directory loaded : {0}" -f $oldPolicyLoadedLocal)
    Write-Host ("Meeting policies        : {0:N0}" -f $oldMeetingCount)
    Write-Host ("Tenant dial plans       : {0:N0}" -f $oldDialPlanCount)
    Write-Host ("Voice-routing policies  : {0:N0}" -f $oldVoiceRoutingCount)
    Write-Host ("SBA policies            : {0:N0}" -f $oldSbaCount)
    Write-Host ("User directory loaded   : {0}" -f $oldUserLoadedLocal)
    Write-Host ("Searchable Teams users  : {0:N0}" -f $oldUserCount)
    Write-Host ''
    Write-Host 'The existing cache remains active unless every requested replacement is loaded and validated successfully.' -ForegroundColor Gray
    if (-not (Confirm-Action -Prompt ("Refresh Teams cached data scope '{0}' now?" -f $Scope) -Default No)) {
        return
    }

    try {
        $newPolicyCache = $null
        $newUserCache = $null
        if ($refreshPolicies) { $newPolicyCache = New-TeamsPolicyDirectoryCacheSnapshot }
        if ($refreshUsers) { $newUserCache = New-TeamsUserDirectoryCacheSnapshot }

        # Commit only after every requested replacement has been built and validated.
        if ($refreshPolicies) { Save-TeamsPolicyDirectoryCache -Cache $newPolicyCache }
        if ($refreshUsers) { Save-TeamsUserDirectoryCache -Cache $newUserCache }

        if ($refreshPolicies) { Write-TeamsPolicyDirectoryReadySummary -Cache $newPolicyCache }
        if ($refreshUsers) { Write-TeamsUserDirectoryReadySummary -Cache $newUserCache }

        $action = switch ($Scope) {
            'Policies' { 'RefreshTeamsPolicyDirectory' }
            'Users'    { 'RefreshTeamsUserDirectory' }
            default    { 'RefreshTeamsCachedData' }
        }
        Write-AuditRecord -Action $action -Target $target `
            -PreviousState ("Meeting={0};DialPlans={1};VoiceRouting={2};SBA={3};Users={4};PolicyLoaded={5};UserLoaded={6}" -f $oldMeetingCount, $oldDialPlanCount, $oldVoiceRoutingCount, $oldSbaCount, $oldUserCount, $oldPolicyLoadedLocal, $oldUserLoadedLocal) `
            -RequestedState ("RefreshScope={0}" -f $Scope) -Result 'Success' -Verified $true `
            -Details ("ReadOnly=True;PoliciesRefreshed={0};UserDirectoryRefreshed={1}" -f $refreshPolicies, $refreshUsers)
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        Write-AuditRecord -Action 'RefreshTeamsCachedData' -Target $target `
            -PreviousState ("Meeting={0};DialPlans={1};VoiceRouting={2};SBA={3};Users={4};PolicyLoaded={5};UserLoaded={6}" -f $oldMeetingCount, $oldDialPlanCount, $oldVoiceRoutingCount, $oldSbaCount, $oldUserCount, $oldPolicyLoadedLocal, $oldUserLoadedLocal) `
            -RequestedState ("RefreshScope={0}" -f $Scope) -Result 'Failed' -Verified $false `
            -Details 'ReadOnly=True;ExistingCachesPreserved=True' -ErrorMessage $message
        throw
    }
}
function Invoke-ManualTeamsCachedDataRefresh {
    while ($true) {
        Write-Host ''
        Write-Host 'Microsoft Teams cached data' -ForegroundColor Cyan
        Write-Host '[1] Refresh Teams policy directory'
        Write-Host '[2] Refresh Teams user directory'
        Write-Host '[3] Refresh all Teams cached data'
        Show-ToolkitNavigationOptions -Service Teams
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Invoke-TeamsCachedDataRefresh -Scope Policies }
            '2' { Invoke-TeamsCachedDataRefresh -Scope Users }
            '3' { Invoke-TeamsCachedDataRefresh -Scope All }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination TeamsHome }
            default { Write-Warning 'Enter a number from 0 through 3.' }
        }
    }
}

function Invoke-TeamsAdministrationMenu {
    $script:CurrentService = 'Teams'
    if (-not (Connect-TeamsService)) {
        Write-Warning ("Microsoft Teams administration is unavailable. {0}" -f $script:TeamsStartupError)
        return
    }
    if (-not $QuickLookup -and -not $script:TeamsPolicyCache -and -not (Initialize-TeamsPolicyDirectory)) { return }

    while ($true) {
        Write-Host ''
        Write-Host 'Microsoft Teams administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'User administration'
        Write-Host '[1] Manage a Teams user by identity or phone number'
        Write-Host ''
        Write-Host 'Bulk CSV operations'
        Write-Host '[2] Import meeting-policy assignments from CSV'
        Write-Host '[3] Import phone and voice assignments from CSV'
        Write-Host '[8] Recheck previous batch (read-only)'
        Write-Host ''
        Write-Host 'Reports and tenant configuration'
        Write-Host '[4] Export meeting-policy assignments to CSV'
        Write-Host '[5] View tenant Teams policy directory'
        Write-Host '[7] Compare two users'
        Write-Host ''
        Write-Host 'Cached service data'
        Write-Host '[6] Manage / refresh Microsoft Teams cached data'
        Write-Host ''
        Write-Host '[0] Exit'

        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Invoke-TeamsUserSelection }
                '2' { Invoke-BulkTeamsMeetingPolicyAssignment }
                '3' { Invoke-BulkTeamsVoiceAssignment }
                '4' { Export-TeamsMeetingPolicyAssignments }
                '5' { Invoke-TeamsPolicyDirectoryMenu }
                '6' { Invoke-ManualTeamsCachedDataRefresh }
                '7' { Invoke-TeamsUserComparison }
                '8' { Invoke-ToolkitBatchRecheckMenu }
                '0' { return }
                '00' { continue }
                default { Write-Warning 'Enter a number from 0 through 8.' }
            }
        }
        catch {
            $destination = Get-ToolkitNavigationDestination -ErrorRecord $_
            if ($destination -eq 'TeamsHome') { continue }
            Write-Host ("Teams operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}
function Get-CompleteTeamsUserDirectory {
    param(
        [string]$Properties = '',
        [switch]$SkipUserPolicies
    )

    $command = Get-Command Get-CsOnlineUser -ErrorAction Stop
    $parameters = @{ ErrorAction = 'Stop' }

    if ($Properties -and $command.Parameters.ContainsKey('Properties')) {
        $parameters['Properties'] = $Properties
    }
    if ($SkipUserPolicies -and $command.Parameters.ContainsKey('SkipUserPolicies')) {
        $parameters['SkipUserPolicies'] = $true
    }

    $resultSizeParameter = $command.Parameters['ResultSize']
    if ($resultSizeParameter) {
        # Current MicrosoftTeams modules expose ResultSize as a numeric type;
        # older releases used an Unlimited value type. Resolve this from the
        # loaded command metadata rather than hardcoding one generation.
        $parameterType = $resultSizeParameter.ParameterType
        $usesNumericResultSize = (
            $parameterType -eq [uint32] -or
            $parameterType -eq [int32] -or
            $parameterType.FullName -in @('System.UInt32', 'System.Int32')
        )
        $parameters['ResultSize'] = if ($usesNumericResultSize) { [uint32]2147483647 } else { 'Unlimited' }
    }

    return @(Get-CsOnlineUser @parameters)
}

function Initialize-StandaloneTeamsPolicyDirectory {
    if ($Fresh -or $RefreshCache) {
        Reload-TeamsPolicyDirectory | Out-Null
        return $true
    }
    $cache = Get-PersistentTeamsPolicyDirectoryCache
    $invalidReason = Get-TeamsPolicyDirectoryCacheInvalidReason -Cache $cache
    if ($invalidReason) {
        Write-Host ''
        Write-Host ("The Microsoft Teams policy directory will be loaded automatically because {0}." -f $invalidReason) -ForegroundColor Yellow
        Reload-TeamsPolicyDirectory | Out-Null
        return $true
    }

    $loadedAt = [DateTime]::Parse(
        (ConvertTo-PlainString (Get-SafeProperty $cache 'LoadedAtUtc')),
        [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::RoundtripKind
    ).ToLocalTime()
    Write-Host ''
    Write-Host 'A cached Microsoft Teams policy directory is available in this PowerShell window.' -ForegroundColor Cyan
    Write-Host ("Loaded                 : {0}" -f $loadedAt)
    Write-Host ("Meeting policies       : {0}" -f @((Get-SafeProperty $cache 'MeetingPolicies')).Count)
    Write-Host ("Tenant dial plans       : {0}" -f @((Get-SafeProperty $cache 'TenantDialPlans')).Count)
    Write-Host ("Voice routing policies  : {0}" -f @((Get-SafeProperty $cache 'VoiceRoutingPolicies')).Count)
    Write-Host ("SBA policies            : {0}" -f @((Get-SafeProperty $cache 'SbaPolicies')).Count)
    Write-Host ''
    Write-Host '[1] Continue with cached Teams policies [default]'
    Write-Host '[2] Reload Teams policies from the tenant'
    Write-Host '[0] Exit'
    while ($true) {
        $selection = (Read-Host 'Selection [1]').Trim()
        if (-not $selection) { $selection = '1' }
        switch ($selection) {
            '1' {
                Save-TeamsPolicyDirectoryCache -Cache $cache
                Write-Host 'Teams policy directory is ready using the cached tenant policies.' -ForegroundColor Green
                return $true
            }
            '2' {
                Reload-TeamsPolicyDirectory | Out-Null
                return $true
            }
            '0' { return $false }
            default { Write-Warning 'Enter 0, 1, or 2.' }
        }
    }
}

function Initialize-StandaloneTeamsUserDirectory {
    $cache = Get-PersistentTeamsUserDirectoryCache
    $invalidReason = Get-TeamsUserDirectoryCacheInvalidReason -Cache $cache
    if ($invalidReason) {
        Write-Host ''
        Write-Host ("The Microsoft Teams user directory will be loaded automatically because {0}." -f $invalidReason) -ForegroundColor Yellow
        try {
            Reload-TeamsUserDirectory | Out-Null
            return $true
        }
        catch {
            Write-Warning ("Microsoft Teams user-directory initialization failed: {0}" -f (Get-ExceptionText $_))
            Write-Host 'Exact UPN/SIP/object-ID and phone-number operations can still use targeted live lookups. Partial-name searches will retry the directory load when needed.' -ForegroundColor Gray
            return $true
        }
    }

    $loadedAt = [DateTime]::Parse(
        (ConvertTo-PlainString (Get-SafeProperty $cache 'LoadedAtUtc')),
        [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::RoundtripKind
    ).ToLocalTime()
    $users = @((Get-SafeProperty -InputObject $cache -Name 'Users' -DefaultValue @()))
    Write-Host ''
    Write-Host 'A cached Microsoft Teams user directory is available in this PowerShell window.' -ForegroundColor Cyan
    Write-Host ("Loaded                 : {0}" -f $loadedAt)
    Write-Host ("Users                  : {0:N0}" -f $users.Count)
    Write-Host ''
    Write-Host '[1] Continue with cached Teams users [default]'
    Write-Host '[2] Reload Teams users from the tenant'
    Write-Host '[0] Exit'
    while ($true) {
        $selection = (Read-Host 'Selection [1]').Trim()
        if (-not $selection) { $selection = '1' }
        switch ($selection) {
            '1' {
                Save-TeamsUserDirectoryCache -Cache $cache
                Write-Host 'Teams user directory is ready using the cached tenant users.' -ForegroundColor Green
                return $true
            }
            '2' {
                Reload-TeamsUserDirectory | Out-Null
                return $true
            }
            '0' { return $false }
            default { Write-Warning 'Enter 0, 1, or 2.' }
        }
    }
}

function Start-M365TeamsAdmin {
    if ($VoicePolicyMapPath) {
        $script:TeamsVoicePolicyMap = Import-TeamsVoicePolicyMap -Path $VoicePolicyMapPath
    }
    Initialize-OutputDirectories
    Write-Host ''
    Write-Host ("{0} v{1}" -f $script:ToolName, $script:ToolVersion) -ForegroundColor Cyan
    Write-Host 'Windows PowerShell 5.1 standalone Microsoft Teams edition'
    Write-Host ("Audit log: {0}" -f $script:AuditPath)
    Write-Host ''
    Write-Host 'Preparing Microsoft Teams administration...' -ForegroundColor Cyan
    if (-not (Initialize-TeamsModule)) { return }
    if (-not (Connect-TeamsService)) { throw $script:TeamsStartupError }
    $tenant = Get-CsTenant -ErrorAction Stop | Select-Object -First 1
    $script:TeamsTenantId = ConvertTo-PlainString (Get-SafeProperty $tenant 'TenantId')
    if (-not $script:TeamsTenantId) {
        throw 'Could not identify the connected Teams tenant. No administration menu was opened.'
    }
    if ($script:Administrator -eq 'Unknown') {
        $connectedAccount = Resolve-TeamsConnectedAccount
        if ($connectedAccount) {
            $script:Administrator = $connectedAccount
        }
    }
    $script:ConnectionContext = "Microsoft Teams | Tenant: $script:TeamsTenantId | Microsoft 365 account: $script:Administrator"
    Write-Host $script:ConnectionContext -ForegroundColor Green
    if ($QuickLookup -and -not $RefreshCache) { Write-Host 'Quick lookup: user and policy directories deferred until needed.' }
    else {
        if (-not (Initialize-StandaloneTeamsPolicyDirectory)) { return }
        if (-not (Initialize-StandaloneTeamsUserDirectory)) { return }
    }
    Invoke-TeamsAdministrationMenu
    Write-Host ''
    Write-Host ("Microsoft Teams session finished. Audit log: {0}" -f $script:AuditPath) -ForegroundColor Green
}

try {
    Start-M365TeamsAdmin
}
catch {
    Write-Host ("Fatal Microsoft Teams error: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
    Write-Host ("Audit location: {0}" -f $script:AuditPath)
    exit 1
}
