#Requires -Version 5.1

[CmdletBinding()]
param(
    [string]$OutputRoot = '',
    [ValidateRange(1, 5)]
    [int]$ReadRetryCount = 4,
    [ValidateRange(1, 3)]
    [int]$WriteAttemptCount = 2,
    [string]$SharePointAdminUrl = '',
    [string]$ProfilePath = '',
    [switch]$Fresh,
    [switch]$RefreshCache,
    [switch]$BulkPreviewOnly
)

Set-StrictMode -Version 2.0
$ErrorActionPreference = 'Stop'

if ($ProfilePath -and -not $Fresh) {
    $profileFile = Get-Item -LiteralPath $ProfilePath -ErrorAction Stop
    $settings = Import-PowerShellDataFile -LiteralPath $profileFile.FullName
    foreach ($setting in 'OutputRoot', 'SharePointAdminUrl') {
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

$script:ToolVersion = '1.3.0'
$script:Administrator = 'Unknown'
$script:ConnectionContext = ''
$script:AuditDirectory = Join-Path $OutputRoot 'Audit'
$script:ExportDirectory = Join-Path $OutputRoot 'Exports'
$script:ReadRetryCount = $ReadRetryCount
$script:WriteAttemptCount = $WriteAttemptCount
$script:ToolkitSessionStateSchemaVersion = 1

$script:ToolName = 'M365 SharePoint Online Administration'
$script:ToolkitSessionStateVariableName = 'M365SharePointAdminSessionStateV300'
$script:SharePointAdminUrl = $SharePointAdminUrl.Trim().TrimEnd('/')
$script:SharePointConnected = $false
$script:SharePointAvailable = $false
$script:SharePointStartupError = ''
$script:SharePointModuleChecked = $false
$script:SharePointModuleImportedThisRun = $false
$script:SharePointSiteCache = $null
$script:SharePointSiteCacheSchemaVersion = 2
$script:SharePointSiteCacheVariableName = 'M365SharePointAdminSiteCacheV300'
$script:SharePointSiteExactIndex = @{}
$script:CurrentService = 'SharePoint'
$script:AuditPath = Join-Path $script:AuditDirectory ('M365-SharePointAdmin-Audit-v2-{0}.csv' -f (Get-Date -Format 'yyyyMMdd'))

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
            SharePointModuleVersion               = ''
SharePointCommandsValidatedVersion    = ''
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
        [ValidateSet('SharePointHome')]
        [string]$Destination
    )
    $exception = New-Object System.OperationCanceledException ("Toolkit navigation: {0}" -f $Destination)
    $exception.Data['M365NavigationDestination'] = $Destination
    return $exception
}
function Invoke-ToolkitNavigation {
    param(
        [Parameter(Mandatory = $true)]
        [ValidateSet('SharePointHome')]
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
        [ValidateSet('SharePoint')]
        [string]$Service,
        [string]$BackLabel = 'Back'
    )
    Write-Host ("[0] {0}" -f $BackLabel)
    Write-Host '[00] SharePoint Online administration'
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
function Test-BooleanTrue {
    param($Value)

    if ($Value -is [bool]) {
        return $Value
    }

    return ((ConvertTo-PlainString $Value) -match '^(?i:true|yes|1)$')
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
        TenantId             = 'Unknown'
        TenantEndpoint       = $script:SharePointAdminUrl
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
        ErrorMessage         = $ErrorMessage
    }

    $record | Export-Csv -Path $script:AuditPath -NoTypeInformation -Append -Encoding UTF8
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
function Test-SharePointAdminUrl {
    param([Parameter(Mandatory = $true)][string]$Url)

    [uri]$parsed = $null
    if (-not [uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$parsed)) {
        return $false
    }
    return ($parsed.Scheme -eq 'https' -and
        $parsed.Host -match '^[a-z0-9-]+-admin\.sharepoint\.com$' -and
        $parsed.AbsolutePath -eq '/')
}
function Assert-SharePointCommands {
    $requiredCommands = @(
        'Connect-SPOService',
        'Get-SPOTenant',
        'Get-SPOSite',
        'Set-SPOSite',
        'Get-SPOUser',
        'Set-SPOUser'
    )
    $availableCommands = @(Get-Command -Name $requiredCommands -ErrorAction SilentlyContinue |
        ForEach-Object { $_.Name })
    $missingCommands = @($requiredCommands | Where-Object { $availableCommands -notcontains $_ })
    if ($missingCommands.Count -gt 0) {
        throw ("The installed Microsoft.Online.SharePoint.PowerShell module does not provide required command(s): {0}. Update it in Windows PowerShell 5.1 with: Update-Module Microsoft.Online.SharePoint.PowerShell" -f ($missingCommands -join ', '))
    }
}
function Initialize-SharePointModule {
    $state = Get-ToolkitSessionState
    $module = Get-Module -Name Microsoft.Online.SharePoint.PowerShell |
        Sort-Object Version -Descending |
        Select-Object -First 1

    if (-not $module) {
        $availableModule = Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell |
            Sort-Object Version -Descending |
            Select-Object -First 1
        if (-not $availableModule) {
            Write-Host 'Microsoft.Online.SharePoint.PowerShell is not installed.'
            if (-not (Confirm-Action -Prompt 'Install Microsoft.Online.SharePoint.PowerShell for the current user and retry startup?' -Default No)) {
                Write-Host 'Installation declined. Exiting without connecting to SharePoint Online.'
                return $null
            }
            Install-Module -Name Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser -ErrorAction Stop | Out-Null
            $availableModule = Get-Module -ListAvailable -Name Microsoft.Online.SharePoint.PowerShell |
                Sort-Object Version -Descending |
                Select-Object -First 1
            if (-not $availableModule) {
                throw 'Microsoft.Online.SharePoint.PowerShell is still unavailable after installation. Check the module path and restart Windows PowerShell.'
            }
        }

        Write-Host ("Loading Microsoft.Online.SharePoint.PowerShell {0}..." -f $availableModule.Version) -ForegroundColor Cyan
        Import-Module -Name $availableModule.Path -Global -ErrorAction Stop
        $script:SharePointModuleImportedThisRun = $true
        $module = Get-Module -Name Microsoft.Online.SharePoint.PowerShell |
            Sort-Object Version -Descending |
            Select-Object -First 1
    }
    else {
        Write-Host ("Microsoft.Online.SharePoint.PowerShell {0} is already loaded." -f $module.Version) -ForegroundColor Green
    }

    if (-not $module) {
        throw 'Microsoft.Online.SharePoint.PowerShell could not be loaded.'
    }

    $moduleVersion = $module.Version.ToString()
    if ((ConvertTo-PlainString (Get-SafeProperty $state 'SharePointCommandsValidatedVersion')) -ne $moduleVersion) {
        Assert-SharePointCommands
        $state.SharePointCommandsValidatedVersion = $moduleVersion
    }

    $state.SharePointModuleVersion = $moduleVersion
    Save-ToolkitSessionState -State $state
    $script:SharePointModuleChecked = $true
    $script:SharePointAvailable = $true
    return $module
}
function Connect-SharePointService {
    if ($script:SharePointConnected) {
        return $true
    }

    if (-not (Test-SharePointAdminUrl -Url $script:SharePointAdminUrl)) {
        throw ("The SharePoint admin URL is invalid: {0}. Use an HTTPS URL such as https://tenant-admin.sharepoint.com." -f $script:SharePointAdminUrl)
    }

    if (-not $script:SharePointAvailable) {
        Initialize-SharePointModule | Out-Null
    }
    if (-not $script:SharePointAvailable) {
        return $false
    }

    Write-Host ("Connecting to SharePoint Online at {0}..." -f $script:SharePointAdminUrl) -ForegroundColor Cyan
    Write-Host 'Use the SharePoint Online sign-in window to authenticate with an administrator account.' -ForegroundColor DarkGray

    # A successful Get-SPOTenant alone does not establish the endpoint of a pre-existing session.
    Connect-SPOService -Url $script:SharePointAdminUrl -ErrorAction Stop
    try {
        Get-SPOTenant -ErrorAction Stop | Out-Null
    }
    catch {
        $validationError = Get-ExceptionText $_
        throw ("SharePoint sign-in completed, but the module did not create a usable administration session. Close this PowerShell window, open a fresh Windows PowerShell 5.1 window, and try again. Details: {0}" -f $validationError)
    }
    $script:ConnectionContext = "SharePoint Online | Admin endpoint: $script:SharePointAdminUrl | Microsoft 365 account: $script:Administrator"
    Write-Host $script:ConnectionContext -ForegroundColor Green

    $script:SharePointConnected = $true
    $script:SharePointStartupError = ''
    return $true
}
function Get-SharePointSiteType {
    param($Site)

    $url = ConvertTo-PlainString (Get-SafeProperty $Site 'Url')
    $template = ConvertTo-PlainString (Get-SafeProperty $Site 'Template')
    $groupId = ConvertTo-PlainString (Get-SafeProperty $Site 'GroupId')
    if ($url -match '(?i)-my\.sharepoint\.com/personal/' -or $template -match '^(?i:SPSPERS)') {
        return 'OneDrive'
    }
    if ($template -match '^(?i:REDIRECTSITE)') {
        return 'Redirect site'
    }
    if ($groupId -and $groupId -notmatch '^0{8}-0{4}-0{4}-0{4}-0{12}$') {
        return 'Microsoft 365 group-connected site'
    }
    if ($template -match '^(?i:SITEPAGEPUBLISHING)') {
        return 'Communication site'
    }
    if ($template -match '^(?i:GROUP|TEAMCHANNEL|STS)') {
        return 'Team site'
    }
    if ($url -and ([uri]$url).AbsolutePath -eq '/') {
        return 'Root site'
    }
    return 'SharePoint site'
}
function ConvertTo-SharePointSiteSummary {
    param([Parameter(Mandatory = $true)]$Site)

    $url = ConvertTo-PlainString (Get-SafeProperty $Site 'Url')
    return [pscustomobject][ordered]@{
        Url                         = $url
        Title                       = ConvertTo-PlainString (Get-SafeProperty $Site 'Title')
        Owner                       = ConvertTo-PlainString (Get-SafeProperty $Site 'Owner')
        Template                    = ConvertTo-PlainString (Get-SafeProperty $Site 'Template')
        SiteType                    = Get-SharePointSiteType -Site $Site
        GroupId                     = ConvertTo-PlainString (Get-SafeProperty $Site 'GroupId')
        LockState                   = ConvertTo-PlainString (Get-SafeProperty $Site 'LockState')
        StorageUsageCurrent         = Get-SafeProperty $Site 'StorageUsageCurrent' 0
        StorageQuota                = Get-SafeProperty $Site 'StorageQuota' 0
        StorageQuotaWarningLevel    = Get-SafeProperty $Site 'StorageQuotaWarningLevel' 0
        StorageQuotaType            = ConvertTo-PlainString (Get-SafeProperty $Site 'StorageQuotaType')
        SharingCapability           = ConvertTo-PlainString (Get-SafeProperty $Site 'SharingCapability')
        LastContentModifiedDate     = Get-SafeProperty $Site 'LastContentModifiedDate'
        Status                      = ConvertTo-PlainString (Get-SafeProperty $Site 'Status')
        IsPersonalSite              = ((Get-SharePointSiteType -Site $Site) -eq 'OneDrive')
    }
}
function Initialize-SharePointSiteExactIndex {
    $script:SharePointSiteExactIndex = @{}
    if (-not $script:SharePointSiteCache) {
        return
    }
    foreach ($site in @((Get-SafeProperty $script:SharePointSiteCache 'Sites' @()))) {
        $url = (ConvertTo-PlainString (Get-SafeProperty $site 'Url')).Trim().TrimEnd('/')
        if ($url) {
            $script:SharePointSiteExactIndex[$url.ToLowerInvariant()] = $site
        }
    }
}
function Save-SharePointSiteDirectoryCache {
    param([Parameter(Mandatory = $true)]$Cache)

    $script:SharePointSiteCache = $Cache
    Initialize-SharePointSiteExactIndex
    Set-Variable -Scope Global -Name $script:SharePointSiteCacheVariableName -Value $Cache -Force
}
function Get-PersistentSharePointSiteDirectoryCache {
    if ($Fresh -or $RefreshCache) { return $null }
    $variable = Get-Variable -Scope Global -Name $script:SharePointSiteCacheVariableName -ErrorAction SilentlyContinue
    if ($variable) {
        return $variable.Value
    }
    return $null
}
function Get-SharePointSiteDirectoryCacheInvalidReason {
    param($Cache)

    if ($null -eq $Cache) {
        return 'it has not been loaded'
    }
    if ((Get-SafeProperty $Cache 'SchemaVersion' 0) -ne $script:SharePointSiteCacheSchemaVersion) {
        return 'its schema version is not supported'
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
    $cachedAdminUrl = (ConvertTo-PlainString (Get-SafeProperty $Cache 'AdminUrl')).TrimEnd('/')
    if (-not $cachedAdminUrl -or $cachedAdminUrl -ine $script:SharePointAdminUrl) {
        return 'it belongs to a different SharePoint admin endpoint'
    }
    $sites = @(Get-SafeProperty $Cache 'Sites' @())
    if ($sites.Count -eq 0) {
        return 'it does not contain any SharePoint or OneDrive sites'
    }
    return ''
}
function Test-SharePointSiteDirectoryCache {
    param($Cache)

    return [string]::IsNullOrWhiteSpace((Get-SharePointSiteDirectoryCacheInvalidReason -Cache $Cache))
}
function New-SharePointSiteDirectoryCacheSnapshot {
    Write-Host ''
    Write-Host 'Loading the live SharePoint Online site directory...' -ForegroundColor Cyan
    Write-Host 'Reading SharePoint sites and OneDrive personal sites. This makes site searches fast for the rest of this PowerShell session.'

    $rawSites = @(Invoke-ReadWithRetry -Operation 'SharePoint and OneDrive site-directory read' -ScriptBlock {
        Get-SPOSite -Limit All -IncludePersonalSite $true -ErrorAction Stop
    })
    $sites = @($rawSites | ForEach-Object { ConvertTo-SharePointSiteSummary -Site $_ })
    $cache = [pscustomobject]@{
        SchemaVersion = $script:SharePointSiteCacheSchemaVersion
        LoadedAtUtc   = [DateTime]::UtcNow.ToString('o')
        AdminUrl      = $script:SharePointAdminUrl
        Account       = $script:Administrator
        Sites         = @($sites)
    }
    if (-not (Test-SharePointSiteDirectoryCache $cache)) {
        throw 'The newly loaded SharePoint Online site directory failed validation.'
    }
    return $cache
}
function Get-SharePointSiteDirectoryLoadedAtLocal {
    param([Parameter(Mandatory = $true)]$Cache)

    $loadedAt = [datetime]::Parse(
        (ConvertTo-PlainString (Get-SafeProperty $Cache 'LoadedAtUtc')),
        [Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::RoundtripKind
    )
    return $loadedAt.ToLocalTime()
}
function Write-SharePointSiteDirectoryReadySummary {
    param([Parameter(Mandatory = $true)]$Cache)

    $sites = @((Get-SafeProperty $Cache 'Sites' @()))
    $oneDriveCount = @($sites | Where-Object { Test-BooleanTrue (Get-SafeProperty $_ 'IsPersonalSite' $false) }).Count
    $sharePointCount = $sites.Count - $oneDriveCount
    Write-Host 'SharePoint Online site directory is ready.' -ForegroundColor Green
    Write-Host ("SharePoint sites : {0:N0}" -f $sharePointCount)
    Write-Host ("OneDrive sites   : {0:N0}" -f $oneDriveCount)
    Write-Host 'This directory will remain cached while this PowerShell window stays open.'
}
function Initialize-SharePointSiteDirectory {
    if ($script:SharePointSiteCache -and (Test-SharePointSiteDirectoryCache $script:SharePointSiteCache)) {
        return $true
    }

    $cache = Get-PersistentSharePointSiteDirectoryCache
    if (Test-SharePointSiteDirectoryCache $cache) {
        Save-SharePointSiteDirectoryCache -Cache $cache
        return $true
    }

    if (-not $script:SharePointConnected) {
        return $false
    }
    $cache = New-SharePointSiteDirectoryCacheSnapshot
    Save-SharePointSiteDirectoryCache -Cache $cache
    Write-SharePointSiteDirectoryReadySummary -Cache $cache
    return $true
}
function Update-SharePointSiteDirectoryCache {
    param([Parameter(Mandatory = $true)]$Site)

    if (-not $script:SharePointSiteCache) {
        return
    }
    $summary = ConvertTo-SharePointSiteSummary -Site $Site
    $url = ConvertTo-PlainString (Get-SafeProperty $summary 'Url')
    $remaining = @((Get-SafeProperty $script:SharePointSiteCache 'Sites' @()) | Where-Object {
        (ConvertTo-PlainString (Get-SafeProperty $_ 'Url')) -ine $url
    })
    $script:SharePointSiteCache.Sites = @($remaining + @($summary))
    Save-SharePointSiteDirectoryCache -Cache $script:SharePointSiteCache
}
function Read-BulkCsvPath {
    param([Parameter(Mandatory = $true)][string]$Purpose)

    while ($true) {
        $path = (Read-Host ("CSV path for {0} (0 to cancel)" -f $Purpose)).Trim().Trim('"')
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
function Get-LiveSharePointSite {
    param([Parameter(Mandatory = $true)][string]$Url)

    $site = Invoke-ReadWithRetry -Operation ("SharePoint site read for {0}" -f $Url) -ScriptBlock {
        Get-SPOSite -Identity $Url -ErrorAction Stop
    }
    if ($null -eq $site) {
        throw ("SharePoint Online returned no site for {0}." -f $Url)
    }
    Update-SharePointSiteDirectoryCache -Site $site
    return $site
}
function New-SharePointSiteTarget {
    param(
        [Parameter(Mandatory = $true)]$Site,
        [string]$SearchText = ''
    )

    $url = ConvertTo-PlainString (Get-SafeProperty $Site 'Url')
    $siteType = Get-SharePointSiteType -Site $Site
    return [pscustomobject][ordered]@{
        DisplayName = if ((ConvertTo-PlainString (Get-SafeProperty $Site 'Title'))) {
            ConvertTo-PlainString (Get-SafeProperty $Site 'Title')
        }
        else { $url }
        Identity    = $url
        ObjectId    = ConvertTo-PlainString (Get-SafeProperty $Site 'GroupId')
        Type        = if ($siteType -eq 'OneDrive') { 'OneDriveSite' } else { 'SharePointSite' }
        SiteType    = $siteType
        SearchText  = $SearchText
        Backend     = 'SharePoint'
        Raw         = $Site
    }
}
function Get-SharePointSiteSearchScore {
    param(
        [Parameter(Mandatory = $true)]$Site,
        [Parameter(Mandatory = $true)][string]$SearchText
    )

    $query = $SearchText.Trim().ToLowerInvariant()
    $url = (ConvertTo-PlainString (Get-SafeProperty $Site 'Url')).ToLowerInvariant()
    $title = (ConvertTo-PlainString (Get-SafeProperty $Site 'Title')).ToLowerInvariant()
    $owner = (ConvertTo-PlainString (Get-SafeProperty $Site 'Owner')).ToLowerInvariant()
    $template = (ConvertTo-PlainString (Get-SafeProperty $Site 'Template')).ToLowerInvariant()
    $type = (ConvertTo-PlainString (Get-SafeProperty $Site 'SiteType')).ToLowerInvariant()
    $leaf = ''
    try { $leaf = ([uri]$url).Segments[-1].Trim('/').Replace('_', ' ').Replace('-', ' ') } catch { }

    $score = 0
    if ($url -eq $query) { $score += 10000 }
    if ($title -eq $query) { $score += 9000 }
    if ($leaf -eq $query) { $score += 8000 }
    if ($url.EndsWith('/' + $query)) { $score += 7000 }
    if ($title.StartsWith($query)) { $score += 2500 }
    if ($leaf.StartsWith($query)) { $score += 2200 }
    if ($url.Contains($query)) { $score += 1800 }
    if ($title.Contains($query)) { $score += 1700 }
    if ($owner.Contains($query)) { $score += 800 }
    if ($template.Contains($query) -or $type.Contains($query)) { $score += 300 }

    foreach ($token in @($query -split '\s+' | Where-Object { $_ })) {
        if ($title.Contains($token)) { $score += 250 }
        if ($url.Contains($token)) { $score += 220 }
        if ($owner.Contains($token)) { $score += 100 }
    }
    return $score
}
function Resolve-SharePointSite {
    param([Parameter(Mandatory = $true)][string]$SearchText)

    if (-not $script:SharePointSiteCache -and -not (Initialize-SharePointSiteDirectory)) {
        throw 'The SharePoint site directory is unavailable.'
    }

    $query = $SearchText.Trim()
    $key = $query.TrimEnd('/').ToLowerInvariant()
    if ($script:SharePointSiteExactIndex.ContainsKey($key)) {
        $summary = $script:SharePointSiteExactIndex[$key]
        $live = Get-LiveSharePointSite -Url (ConvertTo-PlainString (Get-SafeProperty $summary 'Url'))
        return New-SharePointSiteTarget -Site $live -SearchText $SearchText
    }

    $tokens = @($query.ToLowerInvariant() -split '\s+' | Where-Object { $_ })
    $matches = @((Get-SafeProperty $script:SharePointSiteCache 'Sites' @()) | Where-Object {
        $haystack = (
            (ConvertTo-PlainString (Get-SafeProperty $_ 'Title')) + ' ' +
            (ConvertTo-PlainString (Get-SafeProperty $_ 'Url')) + ' ' +
            (ConvertTo-PlainString (Get-SafeProperty $_ 'Owner')) + ' ' +
            (ConvertTo-PlainString (Get-SafeProperty $_ 'Template')) + ' ' +
            (ConvertTo-PlainString (Get-SafeProperty $_ 'SiteType'))
        ).ToLowerInvariant()
        $allTokensMatch = $true
        foreach ($token in $tokens) {
            if (-not $haystack.Contains($token)) {
                $allTokensMatch = $false
                break
            }
        }
        $allTokensMatch
    } | ForEach-Object {
        [pscustomobject]@{
            Site  = $_
            Score = Get-SharePointSiteSearchScore -Site $_ -SearchText $query
        }
    } | Sort-Object Score, @{ Expression = { ConvertTo-PlainString (Get-SafeProperty $_.Site 'Title') } })

    if ($matches.Count -eq 0) {
        return $null
    }
    if ($matches.Count -eq 1) {
        $live = Get-LiveSharePointSite -Url (ConvertTo-PlainString (Get-SafeProperty $matches[0].Site 'Url'))
        return New-SharePointSiteTarget -Site $live -SearchText $SearchText
    }

    $shown = @($matches | Select-Object -Last 20)
    Write-Host ''
    Write-Host ("Multiple SharePoint or OneDrive sites found for '{0}'" -f $SearchText) -ForegroundColor Cyan
    Write-Host 'The closest matches are at the bottom of this list.'
    for ($index = 0; $index -lt $shown.Count; $index++) {
        $site = $shown[$index].Site
        Write-Host ''
        Write-Host ("[{0}] {1}" -f ($index + 1), (ConvertTo-PlainString (Get-SafeProperty $site 'Title')))
        Write-Host ("    URL   : {0}" -f (ConvertTo-PlainString (Get-SafeProperty $site 'Url')))
        Write-Host ("    Type  : {0}" -f (ConvertTo-PlainString (Get-SafeProperty $site 'SiteType')))
        Write-Host ("    Owner : {0}" -f (ConvertTo-PlainString (Get-SafeProperty $site 'Owner')))
    }
    if ($matches.Count -gt $shown.Count) {
        Write-Host ''
        Write-Host ("Showing the best {0} of {1} matches." -f $shown.Count, $matches.Count)
    }
    Show-ToolkitNavigationOptions -Service SharePoint -BackLabel 'Cancel'

    while ($true) {
        $selection = (Read-Host 'Select site').Trim()
        if ($selection -eq '0') { return $null }
        if ($selection -eq '00') { Invoke-ToolkitNavigation -Destination SharePointHome }
        $number = 0
        if ([int]::TryParse($selection, [ref]$number) -and $number -ge 1 -and $number -le $shown.Count) {
            $selected = $shown[$number - 1].Site
            $live = Get-LiveSharePointSite -Url (ConvertTo-PlainString (Get-SafeProperty $selected 'Url'))
            return New-SharePointSiteTarget -Site $live -SearchText $SearchText
        }
        Write-Warning ("Enter a number from 1 through {0}, 0, 00." -f $shown.Count)
    }
}
function Read-SharePointSite {
    while ($true) {
        $text = (Read-Host 'SharePoint site title, URL, owner, template, or OneDrive user (0/00 for SharePoint menu)').Trim()
        if ($text -eq '0' -or $text -eq '00') { return $null }
        if (-not $text) {
            Write-Warning 'Enter a site search value, 0, 00.'
            continue
        }
        $target = Resolve-SharePointSite -SearchText $text
        if ($target) {
            Write-Host ("Resolved site: {0} <{1}>" -f $target.DisplayName, $target.Identity) -ForegroundColor Green
            return $target
        }
        Write-Warning ("No cached SharePoint or OneDrive site matched '{0}'. Refresh the service-data caches if the site was created recently." -f $text)
    }
}
function Show-CurrentSharePointSiteBanner {
    param([Parameter(Mandatory = $true)]$Target)

    Write-Host ''
    Write-Host ("Currently managing SharePoint site: {0} <{1}>" -f $Target.DisplayName, $Target.Identity) -ForegroundColor Cyan
    Write-Host ("Site type                         : {0}" -f $Target.SiteType)
}
function Get-SharePointCustomScriptState {
    param([Parameter(Mandatory = $true)]$Site)

    # Identity reads can expose the denial setting as Enabled/Disabled rather than a Boolean.
    $deny = ConvertTo-PlainString (Get-SafeProperty $Site 'DenyAddAndCustomizePages')
    switch ($deny) {
        'True'     { return 'Blocked' }
        'Enabled'  { return 'Blocked' }
        '1'        { return 'Blocked' }
        'False'    { return 'Allowed' }
        'Disabled' { return 'Allowed' }
        '0'        { return 'Allowed' }
        default    { return 'Unknown' }
    }
}
function Get-SharePointSiteInspector {
    param([Parameter(Mandatory = $true)]$Target)

    $site = Get-LiveSharePointSite -Url $Target.Identity
    $used = [double](Get-SafeProperty $site 'StorageUsageCurrent' 0)
    $quota = [double](Get-SafeProperty $site 'StorageQuota' 0)
    $percent = if ($quota -gt 0) { [math]::Round(($used / $quota) * 100, 2) } else { 0 }
    return [pscustomobject][ordered]@{
        Title                            = ConvertTo-PlainString (Get-SafeProperty $site 'Title')
        Url                              = ConvertTo-PlainString (Get-SafeProperty $site 'Url')
        SiteType                         = Get-SharePointSiteType -Site $site
        Template                         = ConvertTo-PlainString (Get-SafeProperty $site 'Template')
        Owner                            = ConvertTo-PlainString (Get-SafeProperty $site 'Owner')
        GroupId                          = ConvertTo-PlainString (Get-SafeProperty $site 'GroupId')
        Status                           = ConvertTo-PlainString (Get-SafeProperty $site 'Status')
        LockState                        = ConvertTo-PlainString (Get-SafeProperty $site 'LockState')
        CustomScriptState                = Get-SharePointCustomScriptState -Site $site
        SharingCapability                = ConvertTo-PlainString (Get-SafeProperty $site 'SharingCapability')
        StorageUsedMB                    = $used
        StorageUsedGB                    = [math]::Round($used / 1024, 2)
        StorageQuotaMB                   = $quota
        StorageQuotaGB                   = [math]::Round($quota / 1024, 2)
        StorageWarningMB                 = Get-SafeProperty $site 'StorageQuotaWarningLevel' 0
        StorageUsedPercent               = $percent
        StorageQuotaType                 = ConvertTo-PlainString (Get-SafeProperty $site 'StorageQuotaType')
        LastContentModifiedDate          = Get-SafeProperty $site 'LastContentModifiedDate'
        Created                          = Get-SafeProperty $site 'Created'
        SensitivityLabel                 = ConvertTo-PlainString (Get-SafeProperty $site 'SensitivityLabel')
        ConditionalAccessPolicy          = ConvertTo-PlainString (Get-SafeProperty $site 'ConditionalAccessPolicy')
        LimitedAccessFileType            = ConvertTo-PlainString (Get-SafeProperty $site 'LimitedAccessFileType')
        DefaultSharingLinkType           = ConvertTo-PlainString (Get-SafeProperty $site 'DefaultSharingLinkType')
        DefaultLinkPermission            = ConvertTo-PlainString (Get-SafeProperty $site 'DefaultLinkPermission')
        AnonymousLinkExpirationInDays    = Get-SafeProperty $site 'AnonymousLinkExpirationInDays'
        OverrideTenantAnonymousLinkExpiry = Get-SafeProperty $site 'OverrideTenantAnonymousLinkExpirationPolicy'
        SharingDomainRestrictionMode     = ConvertTo-PlainString (Get-SafeProperty $site 'SharingDomainRestrictionMode')
        SharingAllowedDomainList         = ConvertTo-PlainString (Get-SafeProperty $site 'SharingAllowedDomainList')
        SharingBlockedDomainList         = ConvertTo-PlainString (Get-SafeProperty $site 'SharingBlockedDomainList')
        AllowDownloadingNonWebViewable   = Get-SafeProperty $site 'AllowDownloadingNonWebViewableFiles'
        DisableFlows                     = Get-SafeProperty $site 'DisableFlows'
        IsTeamsConnected                 = Get-SafeProperty $site 'IsTeamsConnected'
        InformationSegment               = ConvertTo-PlainString (Get-SafeProperty $site 'InformationSegment')
        InspectedAtLocal                 = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
        InspectedAtUtc                   = [DateTime]::UtcNow.ToString('yyyy-MM-dd HH:mm:ssZ')
    }
}
function Show-SharePointSiteInspector {
    param([Parameter(Mandatory = $true)]$Target)

    Write-Host ''
    Write-Host 'SharePoint site inspector' -ForegroundColor Cyan
    Get-SharePointSiteInspector -Target $Target | Format-List | Out-Host
    Write-AuditRecord -Action 'InspectSharePointSite' -Target $Target -Result 'Success' -Verified $true
}
function Export-SharePointSiteInspector {
    param([Parameter(Mandatory = $true)]$Target)

    Initialize-OutputDirectories
    $path = Join-Path $script:ExportDirectory ("SharePointSiteInspector-{0}-{1}.csv" -f
        (ConvertTo-SafeFileName $Target.DisplayName), (Get-Date -Format 'yyyyMMdd-HHmmss'))
    Get-SharePointSiteInspector -Target $Target |
        Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    Write-AuditRecord -Action 'ExportSharePointSiteInspector' -Target $Target -Result 'Success' -Verified $true -Details $path
    Write-Host ("SharePoint site inspector export created: {0}" -f $path) -ForegroundColor Green
}
function Get-NormalizedSharePointLogin {
    param($LoginName)

    $text = (ConvertTo-PlainString $LoginName).Trim()
    if ($text -match '\|([^|]+@[^|]+)$') {
        return $Matches[1].ToLowerInvariant()
    }
    return $text.ToLowerInvariant()
}
function Get-SharePointSiteAdministrators {
    param([Parameter(Mandatory = $true)]$Target)

    try {
        $users = @(Invoke-ReadWithRetry -Operation ("SharePoint site-user read for {0}" -f $Target.Identity) -ScriptBlock {
            Get-SPOUser -Site $Target.Identity -Limit All -ErrorAction Stop
        })
    }
    catch {
        throw ("Site administrators could not be read. Your SharePoint administrator may also need site-collection administrator access to this site. Details: {0}" -f (Get-ExceptionText $_))
    }
    return @($users | Where-Object { Test-BooleanTrue (Get-SafeProperty $_ 'IsSiteAdmin' $false) } | ForEach-Object {
        [pscustomobject][ordered]@{
            DisplayName = ConvertTo-PlainString (Get-SafeProperty $_ 'DisplayName')
            LoginName   = ConvertTo-PlainString (Get-SafeProperty $_ 'LoginName')
            Email       = ConvertTo-PlainString (Get-SafeProperty $_ 'Email')
            IsSiteAdmin = $true
            IsGroup     = Get-SafeProperty $_ 'IsGroup'
        }
    } | Sort-Object DisplayName, LoginName)
}
function Test-SharePointSiteAdministrator {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][string]$UserPrincipalName
    )

    $wanted = $UserPrincipalName.Trim().ToLowerInvariant()
    return @((Get-SharePointSiteAdministrators -Target $Target) | Where-Object {
        (Get-NormalizedSharePointLogin (Get-SafeProperty $_ 'LoginName')) -eq $wanted -or
        (ConvertTo-PlainString (Get-SafeProperty $_ 'Email')).ToLowerInvariant() -eq $wanted
    }).Count -gt 0
}
function Show-SharePointSiteAdministrators {
    param([Parameter(Mandatory = $true)]$Target)

    $admins = @(Get-SharePointSiteAdministrators -Target $Target)
    Write-Host ''
    Write-Host 'Site collection administrators' -ForegroundColor Cyan
    if ($admins.Count -eq 0) {
        Write-Warning 'No site collection administrators were returned.'
        return
    }
    $admins | Format-Table DisplayName, Email, LoginName -AutoSize | Out-Host
}
function Export-SharePointSiteAdministrators {
    param([Parameter(Mandatory = $true)]$Target)

    Initialize-OutputDirectories
    $path = Join-Path $script:ExportDirectory ("SharePointSiteAdmins-{0}-{1}.csv" -f
        (ConvertTo-SafeFileName $Target.DisplayName), (Get-Date -Format 'yyyyMMdd-HHmmss'))
    $admins = @(Get-SharePointSiteAdministrators -Target $Target)
    $exportRows = @($admins | ForEach-Object {
        [pscustomobject][ordered]@{
            SiteTitle       = $Target.DisplayName
            SiteUrl         = $Target.Identity
            SiteType        = $Target.SiteType
            AdminDisplayName = $_.DisplayName
            AdminEmail      = $_.Email
            AdminLoginName  = $_.LoginName
            ExportedAtLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
        }
    })
    if ($exportRows.Count -eq 0) {
        $exportRows = @([pscustomobject][ordered]@{
            SiteTitle = $Target.DisplayName; SiteUrl = $Target.Identity; SiteType = $Target.SiteType
            AdminDisplayName = ''; AdminEmail = ''; AdminLoginName = ''
            ExportedAtLocal = (Get-Date).ToString('yyyy-MM-dd HH:mm:ss zzz')
        })
    }
    $exportRows | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    Write-AuditRecord -Action 'ExportSharePointSiteAdmins' -Target $Target -Result 'Success' -Verified $true -Details $path
    Write-Host ("Site-administrator export created: {0}" -f $path) -ForegroundColor Green
}
function Invoke-SharePointStateChange {
    param(
        [Parameter(Mandatory = $true)][string]$ActionName,
        [Parameter(Mandatory = $true)]$Target,
        $Subject,
        [Parameter(Mandatory = $true)][AllowEmptyString()][string]$PreviousState,
        [Parameter(Mandatory = $true)][string]$RequestedState,
        [Parameter(Mandatory = $true)][scriptblock]$ReadState,
        [Parameter(Mandatory = $true)][scriptblock]$WriteAction,
        [int]$VerificationTimeoutSeconds = 30,
        [string]$Details = ''
    )

    $lastError = ''
    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        $current = ConvertTo-PlainString (& $ReadState)
        if ($current -ieq $RequestedState) {
            Write-AuditRecord -Action $ActionName -Target $Target -Subject $Subject -PreviousState $PreviousState -RequestedState $RequestedState -Result 'Success' -Verified $true -Details $Details
            return $true
        }
        try {
            & $WriteAction
        }
        catch {
            $lastError = Get-ExceptionText $_
            $afterError = ConvertTo-PlainString (& $ReadState)
            if ($afterError -ieq $RequestedState) {
                $verifiedDetails = 'The desired state was verified after the service returned an error.'
                if ($Details) { $verifiedDetails = "$Details; $verifiedDetails" }
                Write-AuditRecord -Action $ActionName -Target $Target -Subject $Subject -PreviousState $PreviousState -RequestedState $RequestedState -Result 'Success' -Verified $true -Details $verifiedDetails
                return $true
            }
            if (-not (Test-TransientError -ErrorRecord $_) -or $attempt -ge $script:WriteAttemptCount) {
                Write-AuditRecord -Action $ActionName -Target $Target -Subject $Subject -PreviousState $PreviousState -RequestedState $RequestedState -Result 'Failed' -Verified $false -Details $Details -ErrorMessage $lastError
                throw
            }
            $delay = Get-RetryDelaySeconds -ErrorRecord $_ -Attempt $attempt
            Write-Warning ("The SharePoint change failed temporarily. The state was rechecked and will be retried in {0} second(s)." -f $delay)
            Start-Sleep -Seconds $delay
            continue
        }

        $deadline = (Get-Date).AddSeconds($VerificationTimeoutSeconds)
        do {
            $current = ConvertTo-PlainString (& $ReadState)
            if ($current -ieq $RequestedState) {
                Write-AuditRecord -Action $ActionName -Target $Target -Subject $Subject -PreviousState $PreviousState -RequestedState $RequestedState -Result 'Success' -Verified $true -Details $Details
                return $true
            }
            Start-Sleep -Seconds 2
        } while ((Get-Date) -lt $deadline)
        $lastError = "The requested state '$RequestedState' was not visible before the verification timeout."
        Write-AuditRecord -Action $ActionName -Target $Target -Subject $Subject -PreviousState $PreviousState -RequestedState $RequestedState -Result 'PendingPropagation' -Verified $false -Details $Details -ErrorMessage $lastError
        throw $lastError
    }

    Write-AuditRecord -Action $ActionName -Target $Target -Subject $Subject -PreviousState $PreviousState -RequestedState $RequestedState -Result 'Failed' -Verified $false -Details $Details -ErrorMessage $lastError
    throw $lastError
}
function Set-SharePointSiteAdministratorSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$User,
        [Parameter(Mandatory = $true)][bool]$Enabled,
        [switch]$SkipConfirmation
    )

    $upn = ConvertTo-PlainString (Get-SafeProperty $User 'Identity')
    $isAdmin = Test-SharePointSiteAdministrator -Target $Target -UserPrincipalName $upn
    if ($isAdmin -eq $Enabled) {
        Write-Host ("No change required: {0} is already {1} site collection administrator access." -f $upn, $(if ($Enabled) { 'granted' } else { 'not granted' })) -ForegroundColor Green
        return 'NoChange'
    }

    if (-not $Enabled) {
        $site = Get-LiveSharePointSite -Url $Target.Identity
        $owner = Get-NormalizedSharePointLogin (Get-SafeProperty $site 'Owner')
        if ($owner -eq $upn.ToLowerInvariant()) {
            throw 'The configured site owner cannot be removed as a site collection administrator. Change the site owner manually first.'
        }
        $admins = @(Get-SharePointSiteAdministrators -Target $Target)
        if ($admins.Count -le 1) {
            throw 'The final known site collection administrator cannot be removed.'
        }
    }

    if (-not $SkipConfirmation) {
        $verb = if ($Enabled) { 'Grant' } else { 'Remove' }
        $default = if ($Enabled) { 'Yes' } else { 'No' }
        if (-not (Confirm-Action -Prompt ("{0} site collection administrator access for {1} on {2}?" -f $verb, $upn, $Target.Identity) -Default $default)) {
            return 'Cancelled'
        }
    }

    $requested = if ($Enabled) { 'Enabled' } else { 'Disabled' }
    $previous = if ($isAdmin) { 'Enabled' } else { 'Disabled' }
    Invoke-SharePointStateChange -ActionName 'SetSharePointSiteAdministrator' -Target $Target -Subject $User `
        -PreviousState $previous -RequestedState $requested `
        -ReadState { if (Test-SharePointSiteAdministrator -Target $Target -UserPrincipalName $upn) { 'Enabled' } else { 'Disabled' } } `
        -WriteAction { Set-SPOUser -Site $Target.Identity -LoginName $upn -IsSiteCollectionAdmin $Enabled -ErrorAction Stop } | Out-Null
    Write-Host ("Site collection administrator change completed and verified for {0}." -f $upn) -ForegroundColor Green
    return 'Success'
}
function Read-SharePointAdminUser {
    while ($true) {
        $upn = (Read-Host 'Complete user UPN/email address (0 to cancel; 00 for SharePoint menu)').Trim()
        if ($upn -eq '0') { return $null }
        if ($upn -eq '00') { Invoke-ToolkitNavigation -Destination SharePointHome }
        if ($upn -notmatch '^[^@\s]+@[^@\s]+\.[^@\s]+$') {
            Write-Warning 'Enter one complete user UPN/email address such as user@example.com, or 0 to cancel.'
            continue
        }
        return [pscustomobject]@{
            DisplayName = $upn
            Identity    = $upn
            ObjectId    = ''
            Type        = 'SharePointUser'
            SearchText  = $upn
        }
    }
}
function Invoke-SharePointSiteAdminMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentSharePointSiteBanner -Target $Target
        Write-Host ''
        Write-Host 'Site collection administrators' -ForegroundColor Cyan
        Write-Host '[1] View current administrators'
        Write-Host '[2] Export current administrators to CSV'
        Write-Host '[3] Add administrator'
        Write-Host '[4] Remove administrator'
        Show-ToolkitNavigationOptions -Service SharePoint
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Show-SharePointSiteAdministrators -Target $Target }
            '2' { Export-SharePointSiteAdministrators -Target $Target }
            '3' {
                $user = Read-SharePointAdminUser
                if ($user) { Set-SharePointSiteAdministratorSafe -Target $Target -User $user -Enabled $true | Out-Null }
            }
            '4' {
                $user = Read-SharePointAdminUser
                if ($user) { Set-SharePointSiteAdministratorSafe -Target $Target -User $user -Enabled $false | Out-Null }
            }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
            default { Write-Warning 'Enter a number from 0 through 4.' }
        }
    }
}
function Get-SharePointStorageQuotaMode {
    param($Site)

    $tenant = $null
    $mode = ConvertTo-PlainString (Get-SafeProperty $Site 'StorageQuotaType')
    if (-not $mode) {
        $tenant = Invoke-ReadWithRetry -Operation 'SharePoint tenant storage configuration read' -ScriptBlock {
            Get-SPOTenant -ErrorAction Stop
        }
        $mode = ConvertTo-PlainString (Get-SafeProperty $tenant 'StorageQuotaType')
        if (-not $mode) {
            $mode = ConvertTo-PlainString (Get-SafeProperty $tenant 'SiteStorageQuotaType')
        }
    }
    return [pscustomobject]@{ Mode = $mode; Tenant = $tenant }
}
function Show-SharePointStorageConfiguration {
    param([Parameter(Mandatory = $true)]$Target)

    $site = Get-LiveSharePointSite -Url $Target.Identity
    $modeInfo = Get-SharePointStorageQuotaMode -Site $site
    $used = [double](Get-SafeProperty $site 'StorageUsageCurrent' 0)
    $quota = [double](Get-SafeProperty $site 'StorageQuota' 0)
    [pscustomobject][ordered]@{
        SiteUrl            = $Target.Identity
        StorageQuotaMode   = if ($modeInfo.Mode) { $modeInfo.Mode } else { 'Not returned by this module version' }
        StorageUsedGB      = [math]::Round($used / 1024, 2)
        StorageQuotaGB     = [math]::Round($quota / 1024, 2)
        WarningLevelGB     = [math]::Round(([double](Get-SafeProperty $site 'StorageQuotaWarningLevel' 0)) / 1024, 2)
        StorageUsedPercent = if ($quota -gt 0) { [math]::Round(($used / $quota) * 100, 2) } else { 0 }
    } | Format-List | Out-Host
}
function ConvertTo-SharePointQuotaMB {
    param([Parameter(Mandatory = $true)][string]$Gigabytes)

    $value = [double]0
    if (-not [double]::TryParse($Gigabytes, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::CurrentCulture, [ref]$value) -and
        -not [double]::TryParse($Gigabytes, [Globalization.NumberStyles]::Number, [Globalization.CultureInfo]::InvariantCulture, [ref]$value)) {
        throw 'Enter a valid number of gigabytes.'
    }
    if ($value -le 0) {
        throw 'Storage quota must be greater than zero.'
    }
    return [int64][math]::Ceiling($value * 1024)
}
function Set-SharePointStorageQuotaSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][int64]$QuotaMB,
        [Parameter(Mandatory = $true)][ValidateRange(1, 99)][int]$WarningPercent,
        [switch]$SkipConfirmation
    )

    $site = Get-LiveSharePointSite -Url $Target.Identity
    $modeInfo = Get-SharePointStorageQuotaMode -Site $site
    if ($modeInfo.Mode -match '^(?i:Automatic)$') {
        throw 'This site reports automatic storage management. Per-site quota changes are blocked; this toolkit will not change the tenant-wide storage mode.'
    }
    $used = [int64](Get-SafeProperty $site 'StorageUsageCurrent' 0)
    if ($QuotaMB -le $used) {
        throw ("The requested quota ({0:N0} MB) must be greater than current usage ({1:N0} MB)." -f $QuotaMB, $used)
    }
    $warningMB = [int64][math]::Floor($QuotaMB * ($WarningPercent / 100))
    $previous = "{0}|{1}" -f (Get-SafeProperty $site 'StorageQuota' 0), (Get-SafeProperty $site 'StorageQuotaWarningLevel' 0)
    $requested = "{0}|{1}" -f $QuotaMB, $warningMB
    if ($previous -eq $requested) {
        Write-Host 'No change required: the requested storage quota and warning level are already configured.' -ForegroundColor Green
        return 'NoChange'
    }

    if (-not $SkipConfirmation) {
        [pscustomobject][ordered]@{
            SiteUrl           = $Target.Identity
            CurrentUsageGB    = [math]::Round($used / 1024, 2)
            RequestedQuotaGB  = [math]::Round($QuotaMB / 1024, 2)
            WarningPercent    = $WarningPercent
            WarningLevelGB    = [math]::Round($warningMB / 1024, 2)
        } | Format-List | Out-Host
        if (-not (Confirm-Action -Prompt 'Apply this SharePoint storage quota?' -Default No)) {
            return 'Cancelled'
        }
    }

    Invoke-SharePointStateChange -ActionName 'SetSharePointStorageQuota' -Target $Target `
        -PreviousState $previous -RequestedState $requested `
        -ReadState {
            $current = Get-LiveSharePointSite -Url $Target.Identity
            "{0}|{1}" -f (Get-SafeProperty $current 'StorageQuota' 0), (Get-SafeProperty $current 'StorageQuotaWarningLevel' 0)
        } `
        -WriteAction {
            Set-SPOSite -Identity $Target.Identity -StorageQuota $QuotaMB -StorageQuotaWarningLevel $warningMB -ErrorAction Stop
        } | Out-Null
    Write-Host 'SharePoint storage quota change completed and verified.' -ForegroundColor Green
    return 'Success'
}
function Reset-OneDriveStorageQuotaSafe {
    param([Parameter(Mandatory = $true)]$Target)

    if ($Target.SiteType -ne 'OneDrive') {
        throw 'Storage quota reset is available only for a OneDrive personal site.'
    }
    $command = Get-Command Set-SPOSite -ErrorAction Stop
    if (-not $command.Parameters.ContainsKey('StorageQuotaReset')) {
        throw 'This SharePoint Online Management Shell version does not support StorageQuotaReset. Update the module and try again.'
    }
    if (-not (Confirm-Action -Prompt ("Reset the OneDrive storage quota for {0} to the tenant default?" -f $Target.Identity) -Default No)) {
        return
    }
    $before = Get-LiveSharePointSite -Url $Target.Identity
    Set-SPOSite -Identity $Target.Identity -StorageQuotaReset -ErrorAction Stop
    try {
        $after = Get-LiveSharePointSite -Url $Target.Identity
        $details = "Observed quota after reset: {0} MB" -f (Get-SafeProperty $after 'StorageQuota')
    }
    catch {
        $details = "Post-reset quota could not be read: {0}" -f (Get-ExceptionText $_)
    }
    Write-AuditRecord -Action 'ResetOneDriveStorageQuota' -Target $Target `
        -PreviousState (ConvertTo-PlainString (Get-SafeProperty $before 'StorageQuota')) `
        -RequestedState 'TenantDefault' -Result 'AcceptedUnverified' -Verified $false -Details $details
    Write-Warning "SharePoint accepted the quota reset, but the effective tenant-default quota was not verified. $details"
}
function Invoke-SharePointStorageMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentSharePointSiteBanner -Target $Target
        Write-Host ''
        Write-Host 'Storage quota administration' -ForegroundColor Cyan
        Write-Host '[1] View current storage usage and quota'
        Write-Host '[2] Set site storage quota'
        if ($Target.SiteType -eq 'OneDrive') {
            Write-Host '[3] Reset OneDrive quota to tenant default'
        }
        Show-ToolkitNavigationOptions -Service SharePoint
        $selection = (Read-Host 'Selection').Trim()
        switch ($selection) {
            '1' { Show-SharePointStorageConfiguration -Target $Target }
            '2' {
                $quotaText = (Read-Host 'New storage quota in GB (0 to cancel)').Trim()
                if ($quotaText -eq '0') { continue }
                try { $quotaMB = ConvertTo-SharePointQuotaMB -Gigabytes $quotaText } catch { Write-Warning (Get-ExceptionText $_); continue }
                $warningText = (Read-Host 'Warning threshold percent [90]').Trim()
                if (-not $warningText) { $warningText = '90' }
                $warning = 0
                if (-not [int]::TryParse($warningText, [ref]$warning) -or $warning -lt 1 -or $warning -gt 99) {
                    Write-Warning 'Enter a warning percentage from 1 through 99.'
                    continue
                }
                Set-SharePointStorageQuotaSafe -Target $Target -QuotaMB $quotaMB -WarningPercent $warning | Out-Null
            }
            '3' {
                if ($Target.SiteType -eq 'OneDrive') { Reset-OneDriveStorageQuotaSafe -Target $Target }
                else { Write-Warning 'Enter 0, 1, or 2.' }
            }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
            default {
                if ($Target.SiteType -eq 'OneDrive') { Write-Warning 'Enter a number from 0 through 3.' }
                else { Write-Warning 'Enter a number from 0 through 2.' }
            }
        }
    }
}
function Test-SharePointRootSite {
    param([Parameter(Mandatory = $true)][string]$Url)

    try { return ([uri]$Url).AbsolutePath -eq '/' } catch { return $false }
}
function Set-SharePointLockStateSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][ValidateSet('Unlock', 'ReadOnly', 'NoAccess')][string]$LockState
    )

    if ((Test-SharePointRootSite -Url $Target.Identity) -and $LockState -ne 'Unlock') {
        throw 'This toolkit blocks locking the tenant root site. Use the SharePoint admin center if an exceptional root-site change is required.'
    }
    $site = Get-LiveSharePointSite -Url $Target.Identity
    $current = ConvertTo-PlainString (Get-SafeProperty $site 'LockState')
    if (-not $current) { $current = 'Unlock' }
    if ($current -ieq $LockState) {
        Write-Host ("No change required: the site lock state is already {0}." -f $LockState) -ForegroundColor Green
        return
    }

    $default = if ($LockState -eq 'Unlock') { 'Yes' } else { 'No' }
    Write-Host ("Site URL          : {0}" -f $Target.Identity)
    Write-Host ("Current lock state: {0}" -f $current)
    Write-Host ("Requested state   : {0}" -f $LockState)
    if ($LockState -eq 'NoAccess') {
        $tenant = Invoke-ReadWithRetry -Operation 'SharePoint NoAccess redirect configuration read' -ScriptBlock {
            Get-SPOTenant -ErrorAction Stop
        }
        $redirect = ConvertTo-PlainString (Get-SafeProperty $tenant 'NoAccessRedirectUrl')
        Write-Host ("NoAccess redirect : {0}" -f $(if ($redirect) { $redirect } else { 'Not configured / not returned' }))
    }
    if (-not (Confirm-Action -Prompt ("Set this site's lock state to {0}?" -f $LockState) -Default $default)) {
        return
    }
    if ($LockState -eq 'NoAccess' -and
        -not (Confirm-Action -Prompt ("Confirm NoAccess for the complete URL {0}. Users will be blocked from the site." -f $Target.Identity) -Default No)) {
        return
    }

    Invoke-SharePointStateChange -ActionName 'SetSharePointLockState' -Target $Target `
        -PreviousState $current -RequestedState $LockState `
        -ReadState {
            $state = ConvertTo-PlainString (Get-SafeProperty (Get-LiveSharePointSite -Url $Target.Identity) 'LockState')
            if ($state) { $state } else { 'Unlock' }
        } `
        -WriteAction { Set-SPOSite -Identity $Target.Identity -LockState $LockState -ErrorAction Stop } | Out-Null
    Write-Host ("SharePoint lock-state change completed and verified: {0}." -f $LockState) -ForegroundColor Green
}
function Invoke-SharePointLockMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentSharePointSiteBanner -Target $Target
        $site = Get-LiveSharePointSite -Url $Target.Identity
        $current = ConvertTo-PlainString (Get-SafeProperty $site 'LockState')
        if (-not $current) { $current = 'Unlock' }
        Write-Host ''
        Write-Host 'Site lock state' -ForegroundColor Cyan
        Write-Host ("Current setting: {0}" -f $current)
        Write-Host '[1] Unlock'
        Write-Host '[2] Read-only'
        Write-Host '[3] No access'
        Show-ToolkitNavigationOptions -Service SharePoint
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Set-SharePointLockStateSafe -Target $Target -LockState Unlock }
            '2' { Set-SharePointLockStateSafe -Target $Target -LockState ReadOnly }
            '3' { Set-SharePointLockStateSafe -Target $Target -LockState NoAccess }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
            default { Write-Warning 'Enter a number from 0 through 3.' }
        }
    }
}
function Set-SharePointCustomScriptStateSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)][ValidateSet('Allowed', 'Blocked')][string]$State
    )

    $site = Get-LiveSharePointSite -Url $Target.Identity
    if ($Target.SiteType -eq 'OneDrive' -or (Get-SharePointSiteType -Site $site) -eq 'OneDrive') {
        throw 'Custom scripts cannot be enabled on an individual OneDrive site. This toolkit does not change the setting on OneDrive sites.'
    }
    $previous = Get-SharePointCustomScriptState -Site $site
    if ($previous -eq $State) {
        Write-Host ("No change required: custom scripts are already {0}." -f $previous) -ForegroundColor Green
        return 'NoChange'
    }

    if ($State -eq 'Allowed') {
        if (Test-SharePointRootSite -Url $Target.Identity) {
            throw 'This toolkit does not allow custom scripts on the tenant root site. You can still block them here.'
        }
        $lockState = ConvertTo-PlainString (Get-SafeProperty $site 'LockState')
        if ($lockState -in @('ReadOnly', 'NoAccess')) {
            throw ("The site is {0}. Unlock the site first before allowing custom scripts." -f $lockState)
        }
    }

    $command = Get-Command Set-SPOSite -ErrorAction Stop
    if (-not $command.Parameters -or -not $command.Parameters.ContainsKey('DenyAddAndCustomizePages')) {
        throw 'Set-SPOSite does not support DenyAddAndCustomizePages. Update Microsoft.Online.SharePoint.PowerShell in Windows PowerShell 5.1 and try again.'
    }

    $deny = $State -eq 'Blocked'
    $prompt = if ($deny) { "Block custom scripts now on $($Target.Identity)?" } else { "Allow custom scripts for up to 24 hours on $($Target.Identity)?" }
    $default = if ($deny) { 'Yes' } else { 'No' }
    if (-not (Confirm-Action -Prompt $prompt -Default $default)) {
        Write-Host 'Custom-script change cancelled.'
        return 'Cancelled'
    }

    $details = if ($deny) { '' } else { 'Temporary=True;MicrosoftResetsWithinHours=24' }
    Invoke-SharePointStateChange -ActionName 'SetSharePointCustomScriptState' -Target $Target `
        -PreviousState $previous -RequestedState $State -Details $details `
        -ReadState { Get-SharePointCustomScriptState -Site (Get-LiveSharePointSite -Url $Target.Identity) } `
        -WriteAction { Set-SPOSite -Identity $Target.Identity -DenyAddAndCustomizePages $deny -ErrorAction Stop } | Out-Null
    Write-Host ("SharePoint custom-script state verified: {0}." -f $State) -ForegroundColor Green
    if (-not $deny) {
        Write-Host 'Microsoft resets this site to Blocked within 24 hours.' -ForegroundColor Yellow
    }
    return 'Success'
}
function Invoke-SharePointCustomScriptMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentSharePointSiteBanner -Target $Target
        $site = Get-LiveSharePointSite -Url $Target.Identity
        $isOneDrive = $Target.SiteType -eq 'OneDrive' -or (Get-SharePointSiteType -Site $site) -eq 'OneDrive'
        Write-Host ''
        Write-Host 'Custom scripts' -ForegroundColor Cyan
        Write-Host ("Current setting: {0}" -f (Get-SharePointCustomScriptState -Site $site))
        Write-Host 'Microsoft resets Allowed to Blocked within 24 hours. There is no supported permanent per-site enable.' -ForegroundColor Yellow
        Write-Host 'Blocking prevents new customizations; existing custom scripts continue to run.'
        if ($isOneDrive) {
            Write-Host 'Read-only: Custom scripts cannot be enabled on an individual OneDrive site. This toolkit does not change the setting on OneDrive sites.' -ForegroundColor Yellow
        }
        else {
            Write-Host '[1] Allow custom scripts for up to 24 hours'
            Write-Host '[2] Block custom scripts now'
        }
        Show-ToolkitNavigationOptions -Service SharePoint
        $selection = (Read-Host 'Selection').Trim()
        switch ($selection) {
            { -not $isOneDrive -and $_ -in @('1', '2') } {
                $state = if ($selection -eq '1') { 'Allowed' } else { 'Blocked' }
                try { Set-SharePointCustomScriptStateSafe -Target $Target -State $state | Out-Null }
                catch { Write-Warning (Get-ExceptionText $_) }
            }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
            default {
                if ($isOneDrive) { Write-Warning 'Enter 0 or 00.' }
                else { Write-Warning 'Enter a number from 0 through 2, or 00.' }
            }
        }
    }
}
function Show-SharePointTenantConfiguration {
    $tenant = Invoke-ReadWithRetry -Operation 'SharePoint tenant configuration read' -ScriptBlock {
        Get-SPOTenant -ErrorAction Stop
    }
    Write-Host ''
    Write-Host 'SharePoint tenant configuration (read-only)' -ForegroundColor Cyan
    [pscustomobject][ordered]@{
        AdminUrl                          = $script:SharePointAdminUrl
        StorageQuotaType                  = ConvertTo-PlainString (Get-SafeProperty $tenant 'StorageQuotaType')
        StorageQuotaMB                    = Get-SafeProperty $tenant 'StorageQuota'
        StorageQuotaAllocatedMB           = Get-SafeProperty $tenant 'StorageQuotaAllocated'
        SharingCapability                 = ConvertTo-PlainString (Get-SafeProperty $tenant 'SharingCapability')
        DefaultSharingLinkType            = ConvertTo-PlainString (Get-SafeProperty $tenant 'DefaultSharingLinkType')
        DefaultLinkPermission             = ConvertTo-PlainString (Get-SafeProperty $tenant 'DefaultLinkPermission')
        RequireAcceptingAccountMatchInvitedAccount = Get-SafeProperty $tenant 'RequireAcceptingAccountMatchInvitedAccount'
        ExternalServicesEnabled           = Get-SafeProperty $tenant 'ExternalServicesEnabled'
        OneDriveStorageQuotaMB            = Get-SafeProperty $tenant 'OneDriveStorageQuota'
        OrphanedPersonalSitesRetentionDays = Get-SafeProperty $tenant 'OrphanedPersonalSitesRetentionPeriod'
        NoAccessRedirectUrl               = ConvertTo-PlainString (Get-SafeProperty $tenant 'NoAccessRedirectUrl')
        ConditionalAccessPolicy           = ConvertTo-PlainString (Get-SafeProperty $tenant 'ConditionalAccessPolicy')
        LegacyAuthProtocolsEnabled        = Get-SafeProperty $tenant 'LegacyAuthProtocolsEnabled'
    } | Format-List | Out-Host
}
function Export-SharePointSiteInventory {
    if (-not $script:SharePointSiteCache) {
        throw 'The SharePoint site cache is not loaded.'
    }
    Initialize-OutputDirectories
    $path = Join-Path $script:ExportDirectory ("SharePointSiteInventory-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    @((Get-SafeProperty $script:SharePointSiteCache 'Sites' @()) | ForEach-Object {
        [pscustomobject][ordered]@{
            Title                    = Get-SafeProperty $_ 'Title'
            Url                      = Get-SafeProperty $_ 'Url'
            SiteType                 = Get-SafeProperty $_ 'SiteType'
            Template                 = Get-SafeProperty $_ 'Template'
            Owner                    = Get-SafeProperty $_ 'Owner'
            GroupId                  = Get-SafeProperty $_ 'GroupId'
            LockState                = Get-SafeProperty $_ 'LockState'
            StorageUsageCurrentMB    = Get-SafeProperty $_ 'StorageUsageCurrent'
            StorageQuotaMB           = Get-SafeProperty $_ 'StorageQuota'
            StorageWarningLevelMB    = Get-SafeProperty $_ 'StorageQuotaWarningLevel'
            StorageQuotaType         = Get-SafeProperty $_ 'StorageQuotaType'
            SharingCapability        = Get-SafeProperty $_ 'SharingCapability'
            LastContentModifiedDate  = Get-SafeProperty $_ 'LastContentModifiedDate'
            Status                   = Get-SafeProperty $_ 'Status'
            CollectionDetail         = 'Session directory cache; use site inspector or live sharing report for exact detailed properties'
            DirectoryLoadedAtLocal   = (Get-SharePointSiteDirectoryLoadedAtLocal -Cache $script:SharePointSiteCache).ToString('yyyy-MM-dd HH:mm:ss zzz')
        }
    }) | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    $target = [pscustomobject]@{ Type = 'SharePointTenant'; DisplayName = $script:SharePointAdminUrl; Identity = $script:SharePointAdminUrl; ObjectId = ''; SearchText = '' }
    Write-AuditRecord -Action 'ExportSharePointSiteInventory' -Target $target -Result 'Success' -Verified $true -Details $path
    Write-Host ("Cached SharePoint and OneDrive inventory exported: {0}" -f $path) -ForegroundColor Green
}
function Export-SharePointSharingReport {
    if (-not $script:SharePointSiteCache) {
        throw 'The SharePoint site cache is not loaded.'
    }
    $sites = @((Get-SafeProperty $script:SharePointSiteCache 'Sites' @()))
    Write-Warning ("This report performs an exact live read for each of {0:N0} sites and may take a long time." -f $sites.Count)
    if (-not (Confirm-Action -Prompt 'Run the complete live SharePoint sharing report?' -Default No)) {
        return
    }

    $rows = New-Object System.Collections.Generic.List[object]
    for ($index = 0; $index -lt $sites.Count; $index++) {
        $summary = $sites[$index]
        $url = ConvertTo-PlainString (Get-SafeProperty $summary 'Url')
        Write-Progress -Activity 'Reading SharePoint sharing configuration' -Status $url -PercentComplete ((($index + 1) / [math]::Max(1, $sites.Count)) * 100)
        try {
            $site = Get-LiveSharePointSite -Url $url
            $rows.Add([pscustomobject][ordered]@{
                Title                         = Get-SafeProperty $site 'Title'
                Url                           = $url
                SiteType                      = Get-SharePointSiteType -Site $site
                Owner                         = Get-SafeProperty $site 'Owner'
                SharingCapability             = Get-SafeProperty $site 'SharingCapability'
                DefaultSharingLinkType         = Get-SafeProperty $site 'DefaultSharingLinkType'
                DefaultLinkPermission          = Get-SafeProperty $site 'DefaultLinkPermission'
                AnonymousLinkExpirationInDays  = Get-SafeProperty $site 'AnonymousLinkExpirationInDays'
                SharingDomainRestrictionMode   = Get-SafeProperty $site 'SharingDomainRestrictionMode'
                SharingAllowedDomainList       = Get-SafeProperty $site 'SharingAllowedDomainList'
                SharingBlockedDomainList       = Get-SafeProperty $site 'SharingBlockedDomainList'
                LockState                      = Get-SafeProperty $site 'LockState'
                CollectionStatus               = 'Success'
                Error                          = ''
            })
        }
        catch {
            $rows.Add([pscustomobject][ordered]@{
                Title = Get-SafeProperty $summary 'Title'; Url = $url; SiteType = Get-SafeProperty $summary 'SiteType'
                Owner = Get-SafeProperty $summary 'Owner'; SharingCapability = ''; DefaultSharingLinkType = ''
                DefaultLinkPermission = ''; AnonymousLinkExpirationInDays = ''; SharingDomainRestrictionMode = ''
                SharingAllowedDomainList = ''; SharingBlockedDomainList = ''; LockState = ''
                CollectionStatus = 'Failed'; Error = Get-ExceptionText $_
            })
        }
    }
    Write-Progress -Activity 'Reading SharePoint sharing configuration' -Completed
    Initialize-OutputDirectories
    $path = Join-Path $script:ExportDirectory ("SharePointSharingReport-{0}.csv" -f (Get-Date -Format 'yyyyMMdd-HHmmss'))
    @($rows.ToArray()) | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    $failed = @($rows.ToArray() | Where-Object { $_.CollectionStatus -eq 'Failed' }).Count
    $target = [pscustomobject]@{ Type = 'SharePointTenant'; DisplayName = $script:SharePointAdminUrl; Identity = $script:SharePointAdminUrl; ObjectId = ''; SearchText = '' }
    Write-AuditRecord -Action 'ExportSharePointSharingReport' -Target $target -Result $(if ($failed) { 'Partial' } else { 'Success' }) -Verified ($failed -eq 0) -Details ("{0}; Failed site reads: {1}" -f $path, $failed)
    Write-Host ("SharePoint sharing report exported: {0}" -f $path) -ForegroundColor Green
    if ($failed) { Write-Warning ("The report contains {0} failed site read(s). Review the CollectionStatus and Error columns." -f $failed) }
}
function Invoke-SharePointReportsMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'SharePoint reports and tenant configuration' -ForegroundColor Cyan
        Write-Host '[1] View tenant configuration'
        Write-Host '[2] Export cached SharePoint and OneDrive inventory to CSV'
        Write-Host '[3] Export live site-sharing configuration to CSV'
        Show-ToolkitNavigationOptions -Service SharePoint -BackLabel 'SharePoint Online administration'
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Show-SharePointTenantConfiguration }
            '2' { Export-SharePointSiteInventory }
            '3' { Export-SharePointSharingReport }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
            default { Write-Warning 'Enter a number from 0 through 3.' }
        }
    }
}
function Invoke-SharePointSiteMenu {
    param([Parameter(Mandatory = $true)]$Target)

    while ($true) {
        Show-CurrentSharePointSiteBanner -Target $Target
        Write-Host ''
        Write-Host 'SharePoint site administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Information and access'
        Write-Host '[1] View site inspector'
        Write-Host '[2] Export site inspector to CSV'
        Write-Host '[3] Manage site collection administrators'
        Write-Host ''
        Write-Host 'Storage and availability'
        Write-Host '[4] Manage storage quota'
        Write-Host '[5] Manage site lock state'
        Write-Host ''
        Write-Host 'Site customization'
        Write-Host '[6] Manage custom scripts'
        Write-Host ''
        Write-Host '[7] Select another SharePoint or OneDrive site'
        Show-ToolkitNavigationOptions -Service SharePoint
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Show-SharePointSiteInspector -Target $Target }
            '2' { Export-SharePointSiteInspector -Target $Target }
            '3' { Invoke-SharePointSiteAdminMenu -Target $Target }
            '4' { Invoke-SharePointStorageMenu -Target $Target }
            '5' { Invoke-SharePointLockMenu -Target $Target }
            '6' { Invoke-SharePointCustomScriptMenu -Target $Target }
            '7' { return 'Another' }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
            default { Write-Warning 'Enter a number from 0 through 7.' }
        }
    }
}
function Invoke-SharePointSiteSelection {
    while ($true) {
        $target = Read-SharePointSite
        if (-not $target) { return }
        $result = Invoke-SharePointSiteMenu -Target $target
        if ($result -ne 'Another') { return }
    }
}
function Export-BulkSharePointRows {
    param(
        [Parameter(Mandatory = $true)]$Rows,
        [Parameter(Mandatory = $true)][string]$Prefix
    )

    Initialize-OutputDirectories
    $path = Join-Path $script:ExportDirectory ("{0}-{1}.csv" -f $Prefix, (Get-Date -Format 'yyyyMMdd-HHmmss'))
    @($Rows) | Export-Csv -Path $path -NoTypeInformation -Encoding UTF8
    Write-Host ("CSV created: {0}" -f $path) -ForegroundColor Green
    return $path
}
function Resolve-BulkSharePointSiteTarget {
    param([Parameter(Mandatory = $true)][string]$Url)

    [uri]$parsed = $null
    if (-not [uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$parsed) -or $parsed.Scheme -ne 'https') {
        throw 'SiteUrl must be one complete HTTPS SharePoint or OneDrive URL.'
    }
    $site = Get-LiveSharePointSite -Url $Url.TrimEnd('/')
    return New-SharePointSiteTarget -Site $site -SearchText $Url
}
function Invoke-BulkSharePointAdminChanges {
    $csvPath = Read-BulkCsvPath -Purpose 'SharePoint site administrator changes'
    if (-not $csvPath) { return }
    $rows = @(Import-Csv -LiteralPath $csvPath)
    Assert-BulkCsvColumns -Rows $rows -RequiredColumns @('SiteUrl', 'UserPrincipalName', 'Action') `
        -ExpectedColumns 'SiteUrl,UserPrincipalName,Action'

    Write-Host ''
    Write-Host 'Preflighting every SharePoint administrator row. No changes are being made yet...' -ForegroundColor Cyan
    $plans = New-Object System.Collections.ArrayList
    $keys = @{}
    for ($index = 0; $index -lt $rows.Count; $index++) {
        $source = $rows[$index]
        $siteUrl = (ConvertTo-PlainString $source.SiteUrl).Trim().TrimEnd('/')
        $upn = (ConvertTo-PlainString $source.UserPrincipalName).Trim()
        $action = (ConvertTo-PlainString $source.Action).Trim()
        $plan = [pscustomobject][ordered]@{
            RowNumber = $index + 2; SiteUrl = $siteUrl; SiteTitle = ''; UserPrincipalName = $upn
            UserDisplayName = ''; Action = $action; CurrentState = ''; PlannedChange = ''
            Status = 'Ready'; Message = ''; SiteTarget = $null; UserTarget = $null
        }
        try {
            if ($action -notmatch '^(?i:Add|Remove)$') { throw "Action must be Add or Remove." }
            $plan.Action = (Get-Culture).TextInfo.ToTitleCase($action.ToLowerInvariant())
            if (-not $upn -or $upn -notmatch '@') { throw 'UserPrincipalName must be a complete user principal name.' }
            $key = ($siteUrl + '|' + $upn).ToLowerInvariant()
            if ($keys.ContainsKey($key)) {
                throw ("Duplicate or contradictory instruction for the same site and user; first seen on row {0}." -f $keys[$key])
            }
            $keys[$key] = $plan.RowNumber
            $target = Resolve-BulkSharePointSiteTarget -Url $siteUrl
            $user = [pscustomobject]@{
                DisplayName = $upn
                Identity    = $upn
                ObjectId    = ''
                Type        = 'SharePointUser'
                SearchText  = $upn
            }
            $current = Test-SharePointSiteAdministrator -Target $target -UserPrincipalName $user.Identity
            $plan.SiteTitle = $target.DisplayName
            $plan.UserPrincipalName = $user.Identity
            $plan.UserDisplayName = $user.DisplayName
            $plan.SiteTarget = $target
            $plan.UserTarget = $user
            $plan.CurrentState = if ($current) { 'Administrator' } else { 'Not administrator' }
            if (($plan.Action -eq 'Add' -and $current) -or ($plan.Action -eq 'Remove' -and -not $current)) {
                $plan.Status = 'NoChange'
                $plan.PlannedChange = 'None'
                $plan.Message = 'Requested state is already present.'
            }
            else {
                $plan.PlannedChange = if ($plan.Action -eq 'Add') { 'Grant site collection administrator' } else { 'Remove site collection administrator' }
                if ($plan.Action -eq 'Remove') {
                    $site = Get-LiveSharePointSite -Url $target.Identity
                    if ((Get-NormalizedSharePointLogin (Get-SafeProperty $site 'Owner')) -eq $user.Identity.ToLowerInvariant()) {
                        throw 'The configured site owner cannot be removed.'
                    }
                    if (@(Get-SharePointSiteAdministrators -Target $target).Count -le 1) {
                        throw 'The final known site collection administrator cannot be removed.'
                    }
                }
            }
        }
        catch {
            $plan.Status = 'Invalid'
            $plan.Message = Get-ExceptionText $_
        }
        [void]$plans.Add($plan)
    }

    $display = @($plans | Select-Object RowNumber, SiteUrl, UserPrincipalName, Action, CurrentState, PlannedChange, Status, Message)
    $display | Format-Table -AutoSize -Wrap | Out-Host
    $preflightPath = Export-BulkSharePointRows -Rows $display -Prefix 'BulkSharePointSiteAdmins-Preflight'
    if ($BulkPreviewOnly) {
        Write-Host "Preview only. No tenant changes were made. Review: $preflightPath"
        return
    }
    if (@($plans | Where-Object { $_.Status -eq 'Invalid' }).Count -gt 0) {
        Write-Warning ("No changes were made because preflight found invalid rows. Correct the CSV using: {0}" -f $preflightPath)
        return
    }
    $ready = @($plans | Where-Object { $_.Status -eq 'Ready' })
    if ($ready.Count -eq 0) {
        Write-Host 'No changes are required.' -ForegroundColor Green
        return
    }
    if (-not (Confirm-Action -Prompt ("Apply {0} SharePoint site-administrator change(s)?" -f $ready.Count) -Default No)) {
        return
    }

    $results = New-Object System.Collections.ArrayList
    foreach ($plan in @($plans)) {
        $status = if ($plan.Status -eq 'NoChange') { 'NoChange' } else { 'Success' }
        $message = $plan.Message
        if ($plan.Status -eq 'Ready') {
            try {
                $outcome = Set-SharePointSiteAdministratorSafe -Target $plan.SiteTarget -User $plan.UserTarget `
                    -Enabled ($plan.Action -eq 'Add') -SkipConfirmation
                $status = $outcome
                $message = 'Completed and verified.'
            }
            catch {
                $status = 'Failed'
                $message = Get-ExceptionText $_
            }
        }
        [void]$results.Add([pscustomobject][ordered]@{
            RowNumber = $plan.RowNumber; SiteUrl = $plan.SiteUrl; UserPrincipalName = $plan.UserPrincipalName
            Action = $plan.Action; Status = $status; Message = $message
        })
    }
    $resultPath = Export-BulkSharePointRows -Rows @($results) -Prefix 'BulkSharePointSiteAdmins-Results'
    $failed = @($results | Where-Object { $_.Status -eq 'Failed' })
    if ($failed.Count -gt 0) {
        $retryPath = Export-BulkSharePointRows -Rows @($failed | Select-Object SiteUrl, UserPrincipalName, Action) -Prefix 'BulkSharePointSiteAdmins-Retry'
        Write-Warning ("{0} change(s) failed. Retry CSV: {1}" -f $failed.Count, $retryPath)
    }
    Write-Host ("Bulk SharePoint administrator processing finished. Results: {0}" -f $resultPath) -ForegroundColor Green
}
function Invoke-BulkSharePointStorageQuotaChanges {
    $csvPath = Read-BulkCsvPath -Purpose 'SharePoint storage quota changes'
    if (-not $csvPath) { return }
    $rows = @(Import-Csv -LiteralPath $csvPath)
    Assert-BulkCsvColumns -Rows $rows -RequiredColumns @('SiteUrl', 'StorageQuotaGB', 'WarningPercent') `
        -ExpectedColumns 'SiteUrl,StorageQuotaGB,WarningPercent'

    Write-Host ''
    Write-Host 'Preflighting every SharePoint storage row. No changes are being made yet...' -ForegroundColor Cyan
    $plans = New-Object System.Collections.ArrayList
    $keys = @{}
    for ($index = 0; $index -lt $rows.Count; $index++) {
        $source = $rows[$index]
        $siteUrl = (ConvertTo-PlainString $source.SiteUrl).Trim().TrimEnd('/')
        $quotaText = (ConvertTo-PlainString $source.StorageQuotaGB).Trim()
        $warningText = (ConvertTo-PlainString $source.WarningPercent).Trim()
        $plan = [pscustomobject][ordered]@{
            RowNumber = $index + 2; SiteUrl = $siteUrl; SiteTitle = ''; StorageQuotaGB = $quotaText
            WarningPercent = $warningText; CurrentUsageGB = ''; CurrentQuotaGB = ''; PlannedChange = ''
            Status = 'Ready'; Message = ''; SiteTarget = $null; QuotaMB = [int64]0; WarningValue = 0
        }
        try {
            $key = $siteUrl.ToLowerInvariant()
            if ($keys.ContainsKey($key)) {
                throw ("Duplicate quota instruction for this site; first seen on row {0}." -f $keys[$key])
            }
            $keys[$key] = $plan.RowNumber
            $quotaMB = ConvertTo-SharePointQuotaMB -Gigabytes $quotaText
            $warning = 0
            if (-not [int]::TryParse($warningText, [ref]$warning) -or $warning -lt 1 -or $warning -gt 99) {
                throw 'WarningPercent must be an integer from 1 through 99.'
            }
            $target = Resolve-BulkSharePointSiteTarget -Url $siteUrl
            $site = Get-LiveSharePointSite -Url $target.Identity
            $modeInfo = Get-SharePointStorageQuotaMode -Site $site
            if ($modeInfo.Mode -match '^(?i:Automatic)$') {
                throw 'This site reports automatic storage management. Per-site quota changes are blocked.'
            }
            $used = [int64](Get-SafeProperty $site 'StorageUsageCurrent' 0)
            if ($quotaMB -le $used) {
                throw ("Requested quota must exceed current usage of {0:N2} GB." -f ($used / 1024))
            }
            $warningMB = [int64][math]::Floor($quotaMB * ($warning / 100))
            $currentQuota = [int64](Get-SafeProperty $site 'StorageQuota' 0)
            $currentWarning = [int64](Get-SafeProperty $site 'StorageQuotaWarningLevel' 0)
            $plan.SiteTitle = $target.DisplayName
            $plan.SiteTarget = $target
            $plan.QuotaMB = $quotaMB
            $plan.WarningValue = $warning
            $plan.CurrentUsageGB = [math]::Round($used / 1024, 2)
            $plan.CurrentQuotaGB = [math]::Round($currentQuota / 1024, 2)
            $plan.StorageQuotaGB = [math]::Round($quotaMB / 1024, 2)
            $plan.WarningPercent = $warning
            if ($currentQuota -eq $quotaMB -and $currentWarning -eq $warningMB) {
                $plan.Status = 'NoChange'
                $plan.PlannedChange = 'None'
                $plan.Message = 'Requested quota and warning level are already configured.'
            }
            else {
                $plan.PlannedChange = ("Set quota to {0:N2} GB; warning {1}%" -f ($quotaMB / 1024), $warning)
            }
        }
        catch {
            $plan.Status = 'Invalid'
            $plan.Message = Get-ExceptionText $_
        }
        [void]$plans.Add($plan)
    }

    $display = @($plans | Select-Object RowNumber, SiteUrl, StorageQuotaGB, WarningPercent, CurrentUsageGB, CurrentQuotaGB, PlannedChange, Status, Message)
    $display | Format-Table -AutoSize -Wrap | Out-Host
    $preflightPath = Export-BulkSharePointRows -Rows $display -Prefix 'BulkSharePointStorageQuota-Preflight'
    if ($BulkPreviewOnly) {
        Write-Host "Preview only. No tenant changes were made. Review: $preflightPath"
        return
    }
    if (@($plans | Where-Object { $_.Status -eq 'Invalid' }).Count -gt 0) {
        Write-Warning ("No changes were made because preflight found invalid rows. Correct the CSV using: {0}" -f $preflightPath)
        return
    }
    $ready = @($plans | Where-Object { $_.Status -eq 'Ready' })
    if ($ready.Count -eq 0) {
        Write-Host 'No changes are required.' -ForegroundColor Green
        return
    }
    if (-not (Confirm-Action -Prompt ("Apply {0} SharePoint storage quota change(s)?" -f $ready.Count) -Default No)) {
        return
    }

    $results = New-Object System.Collections.ArrayList
    foreach ($plan in @($plans)) {
        $status = if ($plan.Status -eq 'NoChange') { 'NoChange' } else { 'Success' }
        $message = $plan.Message
        if ($plan.Status -eq 'Ready') {
            try {
                $outcome = Set-SharePointStorageQuotaSafe -Target $plan.SiteTarget -QuotaMB $plan.QuotaMB `
                    -WarningPercent $plan.WarningValue -SkipConfirmation
                $status = $outcome
                $message = 'Completed and verified.'
            }
            catch {
                $status = 'Failed'
                $message = Get-ExceptionText $_
            }
        }
        [void]$results.Add([pscustomobject][ordered]@{
            RowNumber = $plan.RowNumber; SiteUrl = $plan.SiteUrl; StorageQuotaGB = $plan.StorageQuotaGB
            WarningPercent = $plan.WarningPercent; Status = $status; Message = $message
        })
    }
    $resultPath = Export-BulkSharePointRows -Rows @($results) -Prefix 'BulkSharePointStorageQuota-Results'
    $failed = @($results | Where-Object { $_.Status -eq 'Failed' })
    if ($failed.Count -gt 0) {
        $retryPath = Export-BulkSharePointRows -Rows @($failed | Select-Object SiteUrl, StorageQuotaGB, WarningPercent) -Prefix 'BulkSharePointStorageQuota-Retry'
        Write-Warning ("{0} change(s) failed. Retry CSV: {1}" -f $failed.Count, $retryPath)
    }
    Write-Host ("Bulk SharePoint storage processing finished. Results: {0}" -f $resultPath) -ForegroundColor Green
}
function Invoke-BulkSharePointOperationsMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'Bulk SharePoint CSV operations' -ForegroundColor Cyan
        Write-Host '[1] Import site-administrator changes from CSV'
        Write-Host '[2] Import site storage quota changes from CSV'
        Show-ToolkitNavigationOptions -Service SharePoint -BackLabel 'SharePoint Online administration'
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Invoke-BulkSharePointAdminChanges }
            '2' { Invoke-BulkSharePointStorageQuotaChanges }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
            default { Write-Warning 'Enter 0, 1, or 2.' }
        }
    }
}
function Invoke-ManualSharePointSiteDirectoryRefresh {
    $oldCache = $script:SharePointSiteCache
    $oldSites = @((Get-SafeProperty -InputObject $oldCache -Name 'Sites' -DefaultValue @()))
    $oldOneDriveCount = @($oldSites | Where-Object { Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsPersonalSite' -DefaultValue $false) }).Count
    $oldSharePointCount = $oldSites.Count - $oldOneDriveCount
    $oldLoadedLocal = 'Unknown'
    if ($oldCache) {
        try { $oldLoadedLocal = (Get-SharePointSiteDirectoryLoadedAtLocal -Cache $oldCache).ToString('yyyy-MM-dd HH:mm:ss zzz') } catch {}
    }
    $target = [pscustomobject]@{
        Type = 'SharePointTenant'; DisplayName = 'SharePoint and OneDrive site directory'
        Identity = $script:SharePointAdminUrl; ObjectId = ''; SearchText = ''
    }

    Write-Host ''
    Write-Host 'SharePoint and OneDrive site-directory refresh' -ForegroundColor Cyan
    Write-Host ''
    Write-Host ("SharePoint sites : {0:N0}" -f $oldSharePointCount)
    Write-Host ("OneDrive sites   : {0:N0}" -f $oldOneDriveCount)
    Write-Host ("Currently loaded : {0}" -f $oldLoadedLocal)
    Write-Host ''
    Write-Host 'Read-only SharePoint operation:' -ForegroundColor Cyan
    Write-Host 'Get-SPOSite -Limit All -IncludePersonalSite $true' -ForegroundColor White
    Write-Host ''
    Write-Host 'The existing cache will remain available if the refresh fails.' -ForegroundColor Gray
    if (-not (Confirm-Action -Prompt 'Force refresh the SharePoint and OneDrive site directory now?' -Default No)) {
        return
    }

    try {
        $newCache = New-SharePointSiteDirectoryCacheSnapshot
        Save-SharePointSiteDirectoryCache -Cache $newCache
        Write-SharePointSiteDirectoryReadySummary -Cache $newCache

        $newSites = @((Get-SafeProperty -InputObject $newCache -Name 'Sites' -DefaultValue @()))
        $newOneDriveCount = @($newSites | Where-Object { Test-BooleanTrue (Get-SafeProperty -InputObject $_ -Name 'IsPersonalSite' -DefaultValue $false) }).Count
        $newSharePointCount = $newSites.Count - $newOneDriveCount
        $newLoadedLocal = Get-SharePointSiteDirectoryLoadedAtLocal -Cache $newCache
        Write-Host ("Previous cache : {0:N0} SharePoint; {1:N0} OneDrive; loaded {2}" -f $oldSharePointCount, $oldOneDriveCount, $oldLoadedLocal) -ForegroundColor Gray
        Write-Host ("Current cache  : {0:N0} SharePoint; {1:N0} OneDrive; loaded {2}" -f $newSharePointCount, $newOneDriveCount, $newLoadedLocal.ToString('yyyy-MM-dd HH:mm:ss zzz')) -ForegroundColor Green
        Write-AuditRecord -Action 'RefreshSharePointSiteDirectory' -Target $target `
            -PreviousState ("SharePoint={0};OneDrive={1};Loaded={2}" -f $oldSharePointCount, $oldOneDriveCount, $oldLoadedLocal) `
            -RequestedState 'Live tenant refresh' -Result 'Success' -Verified $true `
            -Details ("ReadOnly=True;Cmdlet=Get-SPOSite;NewSharePoint={0};NewOneDrive={1};NewLoaded={2}" -f $newSharePointCount, $newOneDriveCount, $newLoadedLocal.ToString('o'))
    }
    catch {
        $message = Get-ExceptionText -ErrorRecord $_
        Write-AuditRecord -Action 'RefreshSharePointSiteDirectory' -Target $target `
            -PreviousState ("SharePoint={0};OneDrive={1};Loaded={2}" -f $oldSharePointCount, $oldOneDriveCount, $oldLoadedLocal) `
            -RequestedState 'Live tenant refresh' -Result 'Failed' -Verified $false `
            -Details 'ReadOnly=True;Cmdlet=Get-SPOSite;ExistingCachePreserved=True' -ErrorMessage $message
        throw
    }
}

function Invoke-SharePointAdministrationMenu {
    $script:CurrentService = 'SharePoint'
    if (-not (Connect-SharePointService)) {
        Write-Warning ("SharePoint Online administration is unavailable. {0}" -f $script:SharePointStartupError)
        return
    }
    if (-not $script:SharePointSiteCache -and -not (Initialize-SharePointSiteDirectory)) { return }

    while ($true) {
        Write-Host ''
        Write-Host 'SharePoint Online administration' -ForegroundColor Cyan
        Write-Host ''
        Write-Host 'Sites and OneDrive'
        Write-Host '[1] Manage a SharePoint or OneDrive site'
        Write-Host '[2] Bulk SharePoint CSV operations'
        Write-Host ''
        Write-Host 'Reports and tenant configuration'
        Write-Host '[3] SharePoint reports and tenant configuration'
        Write-Host ''
        Write-Host 'Cached service data'
        Write-Host '[4] Force refresh SharePoint and OneDrive site directory'
        Write-Host ''
        Write-Host '[0] Exit'
        try {
            switch ((Read-Host 'Selection').Trim()) {
                '1' { Invoke-SharePointSiteSelection }
                '2' { Invoke-BulkSharePointOperationsMenu }
                '3' { Invoke-SharePointReportsMenu }
                '4' { Invoke-ManualSharePointSiteDirectoryRefresh }
                '0' { return }
                '00' { continue }
                default { Write-Warning 'Enter a number from 0 through 4.' }
            }
        }
        catch {
            $destination = Get-ToolkitNavigationDestination -ErrorRecord $_
            if ($destination -eq 'SharePointHome') { continue }
            Write-Host ("SharePoint operation failed: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
        }
    }
}

function Initialize-StandaloneSharePointSiteDirectory {
    $cache = Get-PersistentSharePointSiteDirectoryCache
    $invalidReason = Get-SharePointSiteDirectoryCacheInvalidReason -Cache $cache
    if ($invalidReason) {
        Write-Host ''
        Write-Host ("The SharePoint Online site directory will be loaded automatically because {0}." -f $invalidReason) -ForegroundColor Yellow
        $cache = New-SharePointSiteDirectoryCacheSnapshot
        Save-SharePointSiteDirectoryCache -Cache $cache
        Write-SharePointSiteDirectoryReadySummary -Cache $cache
        return $true
    }

    $loadedAt = Get-SharePointSiteDirectoryLoadedAtLocal -Cache $cache
    $sites = @((Get-SafeProperty $cache 'Sites' @()))
    $oneDriveCount = @($sites | Where-Object { Test-BooleanTrue (Get-SafeProperty $_ 'IsPersonalSite' $false) }).Count
    Write-Host ''
    Write-Host 'A cached SharePoint Online site directory is available in this PowerShell window.' -ForegroundColor Cyan
    Write-Host ("Loaded           : {0}" -f $loadedAt)
    Write-Host ("SharePoint sites : {0:N0}" -f ($sites.Count - $oneDriveCount))
    Write-Host ("OneDrive sites   : {0:N0}" -f $oneDriveCount)
    Write-Host ''
    Write-Host '[1] Continue with cached site directory [default]'
    Write-Host '[2] Reload SharePoint and OneDrive sites'
    Write-Host '[0] Exit'
    while ($true) {
        $selection = (Read-Host 'Selection [1]').Trim()
        if (-not $selection) { $selection = '1' }
        switch ($selection) {
            '1' {
                Save-SharePointSiteDirectoryCache -Cache $cache
                Write-Host 'SharePoint and OneDrive site search is ready from cache.' -ForegroundColor Green
                return $true
            }
            '2' {
                $newCache = New-SharePointSiteDirectoryCacheSnapshot
                Save-SharePointSiteDirectoryCache -Cache $newCache
                Write-SharePointSiteDirectoryReadySummary -Cache $newCache
                return $true
            }
            '0' { return $false }
            default { Write-Warning 'Enter 0, 1, or 2.' }
        }
    }
}

function Start-M365SharePointAdmin {
    if (-not $script:SharePointAdminUrl) {
        $script:SharePointAdminUrl = (Read-Host 'SharePoint admin URL (Enter to quit)').Trim().TrimEnd('/')
        if (-not $script:SharePointAdminUrl) { return }
    }
    if (-not (Test-SharePointAdminUrl -Url $script:SharePointAdminUrl)) {
        throw 'Enter a SharePoint admin URL such as https://example-tenant-admin.sharepoint.com.'
    }
    Initialize-OutputDirectories
    Write-Host ''
    Write-Host ("{0} v{1}" -f $script:ToolName, $script:ToolVersion) -ForegroundColor Cyan
    Write-Host 'Windows PowerShell 5.1 standalone SharePoint Online edition'
    Write-Host ("Admin URL: {0}" -f $script:SharePointAdminUrl)
    Write-Host ("Audit log: {0}" -f $script:AuditPath)
    Write-Host ''
    Write-Host 'Preparing SharePoint Online administration...' -ForegroundColor Cyan
    if (-not (Initialize-SharePointModule)) { return }
    if (-not (Connect-SharePointService)) { throw $script:SharePointStartupError }
    if (-not (Initialize-StandaloneSharePointSiteDirectory)) { return }
    Invoke-SharePointAdministrationMenu
    Write-Host ''
    Write-Host ("SharePoint Online session finished. Audit log: {0}" -f $script:AuditPath) -ForegroundColor Green
}

try {
    Start-M365SharePointAdmin
}
catch {
    Write-Host ("Fatal SharePoint Online error: {0}" -f (Get-ExceptionText $_)) -ForegroundColor Red
    Write-Host ("Audit location: {0}" -f $script:AuditPath)
    exit 1
}
