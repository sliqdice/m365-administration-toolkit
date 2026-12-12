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
    [switch]$BulkPreviewOnly,
    [switch]$QuickLookup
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

$script:ToolVersion = '1.4.0'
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
        if ($answer -eq '00') { Invoke-ToolkitNavigation -Destination SharePointHome }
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
function Test-SharePointAdminUrl {
    param([Parameter(Mandatory = $true)][string]$Url)

    [uri]$parsed = $null
    if (-not [uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$parsed)) {
        return $false
    }
    return ($parsed.Scheme -eq 'https' -and
        $parsed.Host -match '^[a-z0-9-]+-admin\.sharepoint\.com$' -and
        $parsed.AbsolutePath -eq '/' -and $parsed.IsDefaultPort -and -not $parsed.UserInfo -and -not $parsed.Query -and -not $parsed.Fragment)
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
    } | Where-Object { $null -ne $_ })
    if (@($rawSites | Where-Object { -not (ConvertTo-CanonicalSharePointSiteUrl (Get-SafeProperty $_ 'Url')) }).Count) {
        throw 'Inventory returned records without valid site URLs. No directory cache was saved.'
    }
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
    if ($QuickLookup -and -not (Confirm-Action -Prompt 'This action needs the SharePoint and OneDrive directory. Load it now?' -Default No)) { return $false }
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
        if ($path -eq '00') { Invoke-ToolkitNavigation -Destination SharePointHome }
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
    param([Parameter(Mandatory = $true)][string]$Url, [switch]$NoCacheUpdate, [switch]$AllowMissing)

    $sites = @(Invoke-ReadWithRetry -Operation ("SharePoint site read for {0}" -f $Url) -ScriptBlock {
        Get-SPOSite -Identity $Url -ErrorAction Stop
    } | Where-Object { $null -ne $_ })
    if ($AllowMissing -and -not $sites.Count) { return $null }
    if ($sites.Count -ne 1) {
        throw ("SharePoint Online did not return exactly one site for {0}." -f $Url)
    }
    $site = $sites[0]
    $key = ConvertTo-CanonicalSharePointSiteUrl $Url
    if (-not $key -or (ConvertTo-CanonicalSharePointSiteUrl (Get-SafeProperty $site 'Url')) -ne $key) {
        throw 'The exact site requested was not returned.'
    }
    if (-not $NoCacheUpdate) { Update-SharePointSiteDirectoryCache -Site $site }
    return $site
}
function ConvertTo-CanonicalSharePointSiteUrl {
    param([string]$Url)
    [uri]$parsed = $null
    if (-not $Url -or $Url -match '[\\\x00-\x20\x7f]' -or $Url -match '(?i)%2f|%5c|/\.{1,2}(?:/|$)' -or
        -not [uri]::TryCreate($Url, [UriKind]::Absolute, [ref]$parsed) -or $parsed.Scheme -ne 'https' -or
        $parsed.Host -notmatch '^[a-z0-9-]+\.sharepoint\.com$' -or -not $parsed.IsDefaultPort -or
        $parsed.UserInfo -or $parsed.Query -or $parsed.Fragment) { return $null }
    return ($parsed.GetLeftPart([UriPartial]::Path).TrimEnd('/').ToLowerInvariant())
}
function Get-SharePointStableSiteId {
    param($Site)
    $id = ConvertTo-PlainString (Get-SafeProperty $Site 'SiteId')
    if (Test-ToolkitGuid $id) { return $id.ToLowerInvariant() }
    return ''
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
        ObjectId    = Get-SharePointStableSiteId $Site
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

    $query = $SearchText.Trim()
    $key = ConvertTo-CanonicalSharePointSiteUrl $query
    if ($key) {
        try { $site = Get-LiveSharePointSite -Url $query.TrimEnd('/') -AllowMissing }
        catch {
            $reason = Get-ExceptionText $_
            if ($reason -notmatch '(?i)(\b404\b|site .*not found|does not exist|cannot find site)') { throw }
            $site = $null
        }
        if ($site) { return (New-SharePointSiteTarget -Site $site -SearchText $SearchText) }
        Write-Warning 'No exact site returned. Enter a fragment to explicitly search the directory.'
        return $null
    }
    if ($query -match '^(?i:https?://)') { throw 'Enter a complete HTTPS site URL without a query or fragment.' }
    if (-not $script:SharePointSiteCache -and -not (Initialize-SharePointSiteDirectory)) {
        return $null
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
        if ($text -eq '0') { return $null }
        if ($text -eq '00') { Invoke-ToolkitNavigation -Destination SharePointHome }
        if (-not $text) {
            Write-Warning 'Enter a site search value, 0, 00.'
            continue
        }
        try {
            $target = Resolve-SharePointSite -SearchText $text
            if ($target) {
                Write-Host ("Resolved site: {0} <{1}>" -f $target.DisplayName, $target.Identity) -ForegroundColor Green
                return $target
            }
        }
        catch { Write-Warning (Get-ExceptionText $_); continue }
        Write-Warning ("No site selected for '{0}'. Try an exact site URL or a different search." -f $text)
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
    if (@($users | Where-Object { $null -ne $_ -and $null -eq (Get-SafeProperty $_ 'IsSiteAdmin') }).Count) {
        throw 'SharePoint returned a principal without its site administrator flag. The admin set is incomplete.'
    }
    return @($users | Where-Object { $null -ne $_ -and (Test-BooleanTrue (Get-SafeProperty $_ 'IsSiteAdmin')) } | ForEach-Object {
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

    $wanted = Get-NormalizedSharePointLogin $UserPrincipalName
    return @((Get-SharePointSiteAdministrators -Target $Target) | Where-Object {
        (Get-NormalizedSharePointLogin (Get-SafeProperty $_ 'LoginName')) -eq $wanted -or
        (Get-NormalizedSharePointLogin (Get-SafeProperty $_ 'Email')) -eq $wanted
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
function New-SharePointChangeOutcome {
    param($Previous, $Requested, $Observed, $WriteAccepted, [string]$Result, [string]$Reason = '', [string]$CorrelationId = ([guid]::NewGuid().ToString()))
    return [pscustomobject][ordered]@{
        Previous = $Previous; Requested = $Requested; Observed = $Observed; WriteAccepted = $WriteAccepted
        Verified = $Result -in @('NoChange', 'Success', 'SuccessAfterVerification')
        Result = $Result; Reason = $Reason; CorrelationId = $CorrelationId
        ObservedAtUtc = [datetime]::UtcNow; RetryEligible = $false
    }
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
    $key = ConvertTo-CanonicalSharePointSiteUrl $script:SharePointAdminUrl
    if (-not $script:SharePointConnected -or -not $key -or -not (Test-SharePointAdminUrl $key)) { throw 'A validated, connected SharePoint admin endpoint is required.' }
    return $key
}
function New-ToolkitBatch {
    $tenantKey = Get-ToolkitTenantKey
    $ticket = (Read-Host 'Optional ticket reference (Enter to skip; 0 to cancel)').Trim()
    if ($ticket -eq '0') { return }
    if ($ticket -eq '00') { Invoke-ToolkitNavigation -Destination SharePointHome }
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
    param($Batch, [int]$RowNumber, [string]$Operation, [string]$Step, $Target, $Subject, $Outcome, [string]$AuditAction)
    $record = [pscustomobject][ordered]@{
        SchemaVersion = '1'; Service = $script:CurrentService; TenantKey = $Batch.TenantKey; ToolVersion = $script:ToolVersion
        BatchId = $Batch.Id; TicketRef = $Batch.Ticket; RowNumber = $RowNumber; CorrelationId = $Outcome.CorrelationId
        Operation = $Operation; Step = $Step; TargetId = $Target.ObjectId; TargetIdentity = ConvertTo-CanonicalSharePointSiteUrl $Target.Identity
        SubjectId = ''; SubjectIdentity = Get-NormalizedSharePointLogin (Get-SafeProperty $Subject 'Identity')
        Previous = ConvertTo-ToolkitLedgerValue $Outcome.Previous; Requested = ConvertTo-ToolkitLedgerValue $Outcome.Requested
        Observed = ConvertTo-ToolkitLedgerValue $Outcome.Observed; WriteAccepted = $Outcome.WriteAccepted; Verified = $Outcome.Verified
        Result = $Outcome.Result; Reason = Protect-EvidenceError $Outcome.Reason; ObservedAtUtc = ([datetimeoffset]$Outcome.ObservedAtUtc).ToString('o')
    }
    $Batch.Rows.Add($record)
    $details = "BatchId=$($Batch.Id);RowNumber=$RowNumber;Step=$Step"
    if ($Batch.Ticket) { $details += ";TicketRef=$($Batch.Ticket)" }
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
        if ($steps.ContainsKey($stepKey)) { throw 'Duplicate step for one source row.' }
        $correlations[$row.CorrelationId] = $true; $steps[$stepKey] = $true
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
            $value = $live.Value; $reason = $live.Reason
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
    $outPath = Get-ToolkitExportPath "Batch-Recheck-$($original[0].BatchId)"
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
    if (-not (ConvertTo-CanonicalSharePointSiteUrl $Row.TargetIdentity) -or ($Row.TargetId -and -not (Test-ToolkitGuid $Row.TargetId)) -or $Row.SubjectId) {
        throw 'Expected a complete HTTPS SharePoint/OneDrive site URL and valid site ID if present.'
    }
    switch -CaseSensitive ($Row.Operation) {
        'SharePointSiteAdmins' {
            if ($Row.Step -cne 'SiteAdministrator' -or $Row.SubjectIdentity -notmatch '^[^@\s|,]+@[^@\s|,]+\.[^@\s|,]+$' -or
                $Requested -cnotin @('Enabled','Disabled')) { throw 'Expected a site administrator step for one complete UPN and Enabled/Disabled.' }
            foreach ($state in @($Previous,$Observed)) { if ($null -ne $state -and $state -cnotin @('Enabled','Disabled')) { throw 'Invalid administrator state.' } }
        }
        'SharePointStorageQuota' {
            if ($Row.Step -cne 'StorageQuotaMB' -or $Row.SubjectIdentity -or -not $Requested) { throw 'Expected a site storage quota step, without a subject.' }
            foreach ($state in @($Requested,$Previous,$Observed)) {
                if ($null -eq $state) { continue }
                if ($state -isnot [string] -or $state -notmatch '^(0|[1-9][0-9]{0,17})\|(0|[1-9][0-9]{0,17})$') { throw 'Quota and warning must be canonical integer MB values.' }
            }
            $parts = $Requested -split '\|'
            if ([long]$parts[0] -le 0 -or [long]$parts[1] -ge [long]$parts[0]) { throw 'Invalid requested quota/warning pair.' }
        }
        default { throw 'Unknown SharePoint operation/step pair.' }
    }
}
function Get-ToolkitLiveBatchState {
    param($Row,[hashtable]$Cache)
    $url = ConvertTo-CanonicalSharePointSiteUrl $Row.TargetIdentity
    if (-not $Cache.ContainsKey($url)) {
        $site = Get-LiveSharePointSite -Url $url -NoCacheUpdate
        if ((ConvertTo-CanonicalSharePointSiteUrl (Get-SafeProperty $site 'Url')) -ne $url) { throw 'The exact site was not returned.' }
        $Cache[$url] = @{ Site = $site; Target = New-SharePointSiteTarget $site; Admins = $null }
    }
    $entry = $Cache[$url]
    if ($Row.TargetId -and -not $entry.Target.ObjectId) { throw 'The expected stable site ID was not exposed by the live read.' }
    if ($Row.TargetId -and $entry.Target.ObjectId -ine $Row.TargetId) { return @{ Value=$null; Status='IdentityMismatch'; Reason='The URL now identifies a different site.' } }
    if ($Row.Step -eq 'StorageQuotaMB') { $value = Get-SharePointQuotaState $entry.Site }
    else {
        if ($null -eq $entry.Admins) { $entry.Admins = @(Get-SharePointSiteAdministrators $entry.Target) }
        $wanted = Get-NormalizedSharePointLogin $Row.SubjectIdentity
        $value = if (@($entry.Admins | Where-Object {
            (Get-NormalizedSharePointLogin $_.LoginName) -eq $wanted -or (Get-NormalizedSharePointLogin $_.Email) -eq $wanted
        }).Count) { 'Enabled' } else { 'Disabled' }
    }
    return @{ Value=$value; Status=''; Reason='' }
}
function Show-SharePointChangeOutcome {
    param($Outcome)
    if ($Outcome.Verified) { Write-Host ("{0}: requested state verified ({1})." -f $Outcome.Result, $Outcome.Observed) -ForegroundColor Green }
    else { Write-Warning ("{0}: {1}" -f $Outcome.Result, $Outcome.Reason) }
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
        [string]$Details = '',
        [string]$CorrelationId = ([guid]::NewGuid().ToString()),
        [switch]$DeferAudit
    )

    $observed = $null
    $accepted = $null
    $result = 'Failed'
    $reason = ''
    $retryEligible = $false
    for ($attempt = 1; $attempt -le $script:WriteAttemptCount; $attempt++) {
        try { $observed = ConvertTo-PlainString (& $ReadState) }
        catch {
            $accepted = $false
            $retryEligible = $false
            $reason = 'Pre-write read failed: ' + (Get-ExceptionText $_)
            break
        }
        if ($observed -ieq $RequestedState) {
            $result = 'NoChange'
            break
        }
        try {
            & $WriteAction | Out-Null
            $accepted = $true
        }
        catch {
            $writeError = $_
            $reason = Get-ExceptionText $writeError
            $rejected = $reason -match '(?i)\b(?:HTTP(?:/\d(?:\.\d)?)?\s+|status(?: code)?\s*[:=]?\s*|^\s*)(400|401|403|404|409|429)\b|access (?:is )?denied|unauthorized|invalid (?:parameter|argument)|too many requests|rejected'
            $accepted = if ($rejected) { $false }
            try { $observed = ConvertTo-PlainString (& $ReadState) }
            catch {
                $observed = $null
                $reason += '; read after write error failed: ' + (Get-ExceptionText $_)
                $result = if ($rejected) { 'Failed' } else { 'VerificationFailed' }
                break
            }
            if ($observed -ieq $RequestedState) {
                $accepted = $null
                $result = 'SuccessAfterVerification'
                break
            }
            $result = if ($rejected) { 'Failed' } else { 'VerificationFailed' }
            $retryEligible = $rejected -and (Test-TransientError $writeError)
            if (-not $retryEligible -or $attempt -ge $script:WriteAttemptCount) { break }
            $delay = Get-RetryDelaySeconds -ErrorRecord $writeError -Attempt $attempt
            Write-Warning ("SharePoint rejected the request temporarily. The state was rechecked; retry in {0} second(s)." -f $delay)
            Start-Sleep -Seconds $delay
            continue
        }

        $deadline = (Get-Date).AddSeconds($VerificationTimeoutSeconds)
        $retryEligible = $false
        $result = 'PendingPropagation'
        $reason = 'Write accepted; the requested state was not visible before the verification timeout.'
        do {
            try { $observed = ConvertTo-PlainString (& $ReadState) }
            catch {
                $observed = $null
                $result = 'VerificationFailed'
                $reason = 'Write accepted; read-back failed: ' + (Get-ExceptionText $_)
                break
            }
            if ($observed -ieq $RequestedState) {
                $result = 'Success'
                $reason = ''
                break
            }
            Start-Sleep -Seconds 2
        } while ((Get-Date) -lt $deadline)
        break
    }

    $outcome = New-SharePointChangeOutcome $PreviousState $RequestedState $observed $accepted $result $reason $CorrelationId
    $outcome.RetryEligible = $retryEligible -and $outcome.Result -eq 'Failed'
    if (-not $DeferAudit) {
        try {
            Write-AuditRecord -Action $ActionName -Target $Target -Subject $Subject -PreviousState $PreviousState -RequestedState $RequestedState `
                -Result $outcome.Result -Verified $outcome.Verified -CorrelationId $outcome.CorrelationId -Details $Details -ErrorMessage (Protect-EvidenceError $outcome.Reason)
        }
        catch { Write-Warning ('Could not append the audit record: ' + (Get-ExceptionText $_)) }
    }
    return $outcome
}
function Set-SharePointSiteAdministratorSafe {
    param(
        [Parameter(Mandatory = $true)]$Target,
        [Parameter(Mandatory = $true)]$User,
        [Parameter(Mandatory = $true)][bool]$Enabled,
        [switch]$SkipConfirmation,
        [string]$CorrelationId = ([guid]::NewGuid().ToString()),
        [string]$Details = '',
        [switch]$DeferAudit
    )

    $upn = ConvertTo-PlainString (Get-SafeProperty $User 'Identity')
    $isAdmin = Test-SharePointSiteAdministrator -Target $Target -UserPrincipalName $upn
    $requested = if ($Enabled) { 'Enabled' } else { 'Disabled' }
    $previous = if ($isAdmin) { 'Enabled' } else { 'Disabled' }

    if (-not $Enabled -and $isAdmin) {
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

    if ($isAdmin -ne $Enabled -and -not $SkipConfirmation) {
        $verb = if ($Enabled) { 'Grant' } else { 'Remove' }
        $default = if ($Enabled) { 'Yes' } else { 'No' }
        if (-not (Confirm-Action -Prompt ("{0} site collection administrator access for {1} on {2}?" -f $verb, $upn, $Target.Identity) -Default $default)) {
            return (New-SharePointChangeOutcome $previous $requested $previous $null 'Cancelled' 'Operator declined.' $CorrelationId)
        }
    }

    $applied = Invoke-SharePointStateChange -ActionName 'SetSharePointSiteAdministrator' -Target $Target -Subject $User `
        -PreviousState $previous -RequestedState $requested -CorrelationId $CorrelationId -Details $Details -DeferAudit:$DeferAudit `
        -ReadState { if (Test-SharePointSiteAdministrator -Target $Target -UserPrincipalName $upn) { 'Enabled' } else { 'Disabled' } } `
        -WriteAction {
            if ($isAdmin -eq $Enabled) { throw 'The state changed since the initial read; review and confirm again.' }
            Set-SPOUser -Site $Target.Identity -LoginName $upn -IsSiteCollectionAdmin $Enabled -ErrorAction Stop
        }
    Show-SharePointChangeOutcome $applied
    return $applied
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
        [switch]$SkipConfirmation,
        [string]$CorrelationId = ([guid]::NewGuid().ToString()),
        [string]$Details = '',
        [switch]$DeferAudit
    )

    $site = Get-LiveSharePointSite -Url $Target.Identity
    $modeInfo = Get-SharePointStorageQuotaMode -Site $site
    if ($modeInfo.Mode -match '^(?i:Automatic)$') {
        throw 'This site reports automatic storage management. Per-site quota changes are blocked; this toolkit will not change the tenant-wide storage mode.'
    }
    $usedText = Get-SafeProperty $site 'StorageUsageCurrent'
    if ($null -eq $usedText) { throw 'Current storage usage is unavailable.' }
    $used = [int64]$usedText
    if ($QuotaMB -le $used) {
        throw ("The requested quota ({0:N0} MB) must be greater than current usage ({1:N0} MB)." -f $QuotaMB, $used)
    }
    $warningMB = [int64][math]::Floor($QuotaMB * ($WarningPercent / 100))
    $previous = Get-SharePointQuotaState $site
    $requested = "{0}|{1}" -f $QuotaMB, $warningMB

    if ($previous -ne $requested -and -not $SkipConfirmation) {
        [pscustomobject][ordered]@{
            SiteUrl           = $Target.Identity
            CurrentUsageGB    = [math]::Round($used / 1024, 2)
            RequestedQuotaGB  = [math]::Round($QuotaMB / 1024, 2)
            WarningPercent    = $WarningPercent
            WarningLevelGB    = [math]::Round($warningMB / 1024, 2)
        } | Format-List | Out-Host
        if (-not (Confirm-Action -Prompt 'Apply this SharePoint storage quota?' -Default No)) {
            return (New-SharePointChangeOutcome $previous $requested $previous $null 'Cancelled' 'Operator declined.' $CorrelationId)
        }
    }

    $outcome = Invoke-SharePointStateChange -ActionName 'SetSharePointStorageQuota' -Target $Target `
        -PreviousState $previous -RequestedState $requested -CorrelationId $CorrelationId -Details $Details -DeferAudit:$DeferAudit `
        -ReadState {
            $current = Get-LiveSharePointSite -Url $Target.Identity
            Get-SharePointQuotaState $current
        } `
        -WriteAction {
            if ($previous -eq $requested) { throw 'The state changed since the initial read; review and confirm again.' }
            Set-SPOSite -Identity $Target.Identity -StorageQuota $QuotaMB -StorageQuotaWarningLevel $warningMB -ErrorAction Stop
        }
    Show-SharePointChangeOutcome $outcome
    return $outcome
}
function Get-SharePointQuotaState {
    param($Site)
    [long]$quota = 0
    [long]$warning = 0
    if (-not [long]::TryParse((ConvertTo-PlainString (Get-SafeProperty $Site 'StorageQuota')), [ref]$quota) -or
        -not [long]::TryParse((ConvertTo-PlainString (Get-SafeProperty $Site 'StorageQuotaWarningLevel')), [ref]$warning)) {
        throw 'SharePoint did not return integer storage quota and warning values.'
    }
    return "$quota|$warning"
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
    if (-not $current) { throw 'Current lock state is unavailable.' }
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

    $outcome = Invoke-SharePointStateChange -ActionName 'SetSharePointLockState' -Target $Target `
        -PreviousState $current -RequestedState $LockState `
        -ReadState {
            $state = ConvertTo-PlainString (Get-SafeProperty (Get-LiveSharePointSite -Url $Target.Identity) 'LockState')
            if (-not $state) { throw 'Lock state was not returned.' }
            $state
        } `
        -WriteAction { Set-SPOSite -Identity $Target.Identity -LockState $LockState -ErrorAction Stop }
    Show-SharePointChangeOutcome $outcome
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
        if (-not $lockState) { throw 'The current lock state is unavailable. Custom-script enable is blocked.' }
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
    $outcome = Invoke-SharePointStateChange -ActionName 'SetSharePointCustomScriptState' -Target $Target `
        -PreviousState $previous -RequestedState $State -Details $details `
        -ReadState {
            $liveState = Get-SharePointCustomScriptState -Site (Get-LiveSharePointSite -Url $Target.Identity)
            if ($liveState -eq 'Unknown') { throw 'The site custom-script state was not returned.' }
            $liveState
        } `
        -WriteAction { Set-SPOSite -Identity $Target.Identity -DenyAddAndCustomizePages $deny -ErrorAction Stop }
    Show-SharePointChangeOutcome $outcome
    if (-not $deny -and $outcome.WriteAccepted -eq $true) {
        Write-Host 'Microsoft resets this site to Blocked within 24 hours.' -ForegroundColor Yellow
    }
    return $outcome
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
    if (-not $script:SharePointSiteCache -and -not (Initialize-SharePointSiteDirectory)) { return }
    Initialize-OutputDirectories
    $path = Get-ToolkitExportPath 'SharePointSiteInventory'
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
    }) | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    $target = [pscustomobject]@{ Type = 'SharePointTenant'; DisplayName = $script:SharePointAdminUrl; Identity = $script:SharePointAdminUrl; ObjectId = ''; SearchText = '' }
    Write-AuditRecord -Action 'ExportSharePointSiteInventory' -Target $target -Result 'Success' -Verified $true -Details $path
    Write-Host ("Cached SharePoint and OneDrive inventory exported: {0}" -f $path) -ForegroundColor Green
}
function Export-SharePointSharingReport {
    param([AllowEmptyCollection()][object[]]$Sites)
    if (-not $PSBoundParameters.ContainsKey('Sites') -and -not $script:SharePointSiteCache -and -not (Initialize-SharePointSiteDirectory)) {
        return
    }
    if (-not $PSBoundParameters.ContainsKey('Sites')) { $Sites = @((Get-SafeProperty $script:SharePointSiteCache 'Sites' @())) }
    $sites = @($Sites | Where-Object { $null -ne $_ })
    Write-Warning ("This report performs an exact live read for each of {0:N0} sites and may take a long time." -f $sites.Count)
    if (-not (Confirm-Action -Prompt 'Run the complete live SharePoint sharing report?' -Default No)) {
        return
    }

    $rows = New-Object System.Collections.Generic.List[object]
    $updates = @{}
    for ($index = 0; $index -lt $sites.Count; $index++) {
        $summary = $sites[$index]
        $url = ConvertTo-PlainString (Get-SafeProperty $summary 'Url')
        Write-Progress -Activity 'Reading SharePoint sharing configuration' -Status $url -PercentComplete ((($index + 1) / [math]::Max(1, $sites.Count)) * 100)
        try {
            $site = Get-LiveSharePointSite -Url $url -NoCacheUpdate
            $updates[(ConvertTo-CanonicalSharePointSiteUrl $url)] = ConvertTo-SharePointSiteSummary $site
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
                SharingAllowedDomainList       = @(Get-SafeProperty $site 'SharingAllowedDomainList') -join ' '
                SharingBlockedDomainList       = @(Get-SafeProperty $site 'SharingBlockedDomainList') -join ' '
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
    if ($script:SharePointSiteCache -and $updates.Count) {
        $merged = @(foreach ($cached in @($script:SharePointSiteCache.Sites)) {
            $key = ConvertTo-CanonicalSharePointSiteUrl $cached.Url
            if ($updates.ContainsKey($key)) { $updates[$key]; $updates.Remove($key) } else { $cached }
        }
        $updates.Values)
        $script:SharePointSiteCache.Sites = $merged
        Save-SharePointSiteDirectoryCache -Cache $script:SharePointSiteCache
    }
    Initialize-OutputDirectories
    $path = Get-ToolkitExportPath 'SharePointSharingReport'
    Export-ToolkitEvidenceCsv -LiteralPath $path -Rows $rows.ToArray() -Columns @('Title','Url','SiteType','Owner','SharingCapability',
        'DefaultSharingLinkType','DefaultLinkPermission','AnonymousLinkExpirationInDays','SharingDomainRestrictionMode','SharingAllowedDomainList',
        'SharingBlockedDomainList','LockState','CollectionStatus','Error')
    $failed = @($rows.ToArray() | Where-Object { $_.CollectionStatus -eq 'Failed' }).Count
    $target = [pscustomobject]@{ Type = 'SharePointTenant'; DisplayName = $script:SharePointAdminUrl; Identity = $script:SharePointAdminUrl; ObjectId = ''; SearchText = '' }
    Write-AuditRecord -Action 'ExportSharePointSharingReport' -Target $target -Result $(if ($failed) { 'Partial' } else { 'Success' }) -Verified ($failed -eq 0) -Details ("{0}; Failed site reads: {1}" -f $path, $failed)
    Write-Host ("SharePoint sharing report exported: {0}" -f $path) -ForegroundColor Green
    if ($failed) { Write-Warning ("The report contains {0} failed site read(s). Review the CollectionStatus and Error columns." -f $failed) }
}
function Get-SharePointSnapshotFields {
    return @('SiteType','Owner','LockState','StorageQuota','StorageUsageCurrent','StorageQuotaWarningLevel','SharingCapability',
        'DefaultSharingLinkType','DefaultLinkPermission','AnonymousLinkExpirationInDays','SharingDomainRestrictionMode',
        'SharingAllowedDomainList','SharingBlockedDomainList','CustomScriptState')
}
function ConvertTo-SharePointDomainSet {
    param($Value)
    if ($null -eq $Value) { return $null }
    return (@($Value | ForEach-Object { $_ -split '[;,\s]+' } | Where-Object { $_ } |
        ForEach-Object { $_.Trim().ToLowerInvariant() } | Sort-Object -Unique) -join ' ')
}
function Write-SharePointCheckpointFile {
    param([string]$Path, $Data)
    # Temp and final files are on the same volume. A failed replace leaves the last
    # committed record intact. A leftover temp file is never loaded as evidence.
    $temporary = "$Path.$([guid]::NewGuid().ToString('N')).tmp"
    try {
        $json = ConvertTo-Json -InputObject $Data -Depth 7 -Compress -ErrorAction Stop
        [IO.File]::WriteAllText($temporary, $json, (New-Object Text.UTF8Encoding($true)))
        if ([IO.File]::Exists($Path)) {
            # Explicit backup pathname avoids .NET Framework's empty backup-path binding.
            $backup = "$temporary.bak"
            [IO.File]::Replace($temporary, $Path, $backup)
            if ([IO.File]::Exists($backup)) { [IO.File]::Delete($backup) }
        }
        else { [IO.File]::Move($temporary, $Path) }
    }
    finally { if ([IO.File]::Exists($temporary)) { [IO.File]::Delete($temporary) } }
}
function Read-SharePointCheckpointFile {
    param([string]$Path)
    # Keep UTC strings as strings even on PowerShell versions that deserialize ISO dates automatically.
    $parameters = @{ InputObject = [IO.File]::ReadAllText($Path); ErrorAction = 'Stop' }
    if ((Get-Command ConvertFrom-Json).Parameters.ContainsKey('DateKind')) { $parameters.DateKind = 'String' }
    return (ConvertFrom-Json @parameters)
}
function Format-SharePointSnapshotUtc {
    param([datetime]$Time = [datetime]::UtcNow)
    # ISO style with a space so older ConvertFrom-Json preserves the value as text.
    return $Time.ToUniversalTime().ToString("yyyy-MM-dd HH:mm:ss.fffffff'Z'", [Globalization.CultureInfo]::InvariantCulture)
}
function Get-SharePointSnapshotTargets {
    param([ValidateSet('All','SharePoint','OneDrive','Explicit')][string]$Scope, [string[]]$Urls)
    $targets = [ordered]@{}
    if ($Scope -eq 'Explicit') {
        foreach ($url in $Urls) {
            $key = ConvertTo-CanonicalSharePointSiteUrl $url.Trim()
            if (-not $key) { throw 'Each selected target must be a complete HTTPS SharePoint or OneDrive site URL.' }
            if (-not $targets.Contains($key)) { $targets[$key] = [pscustomobject]@{ Url=$key; SiteType='' } }
        }
        if (-not $targets.Count) { throw 'Supply at least one validated site URL.' }
        return [pscustomobject]@{ Source='Operator-selected URLs'; LoadedAtUtc=Format-SharePointSnapshotUtc; InventoryComplete=$false; Targets=@($targets.Values) }
    }
    # A new scoped capture is based on a fresh enumeration; do not replace the
    # current interactive directory with a filtered snapshot.
    $directory = New-SharePointSiteDirectoryCacheSnapshot
    foreach ($site in $directory.Sites) {
        if ($Scope -eq 'SharePoint' -and $site.SiteType -eq 'OneDrive') { continue }
        if ($Scope -eq 'OneDrive' -and $site.SiteType -ne 'OneDrive') { continue }
        $key = ConvertTo-CanonicalSharePointSiteUrl $site.Url
        if (-not $key) { throw 'Inventory contained an invalid site URL; a complete scope cannot be claimed.' }
        if (-not $targets.Contains($key)) { $targets[$key] = [pscustomobject]@{ Url=$key; SiteType=$site.SiteType } }
    }
    return [pscustomobject]@{ Source='Fresh Get-SPOSite directory'; LoadedAtUtc=Format-SharePointSnapshotUtc ([datetime]$directory.LoadedAtUtc); InventoryComplete=$true; Targets=@($targets.Values) }
}
function New-SharePointSnapshot {
    param([ValidateSet('All','SharePoint','OneDrive','Explicit')][string]$Scope,$Inventory)
    Initialize-OutputDirectories
    $captureId = [guid]::NewGuid().ToString()
    $path = Join-Path $script:ExportDirectory "SharePointSnapshot-v1-$captureId.manifest.json"
    $manifest = [pscustomobject][ordered]@{
        SchemaVersion=1; Service='SharePoint'; TenantKey=Get-ToolkitTenantKey; CaptureId=$captureId
        Scope=$Scope; InventorySource=$Inventory.Source; InventoryLoadedAtUtc=$Inventory.LoadedAtUtc; InventoryComplete=$Inventory.InventoryComplete
        Targets=@($Inventory.Targets); ExpectedCount=$Inventory.Targets.Count; StartedAtUtc=Format-SharePointSnapshotUtc
        Complete=$false; RecordedCount=0; SuccessfulCount=0; FailedCount=0
    }
    [void][IO.Directory]::CreateDirectory([IO.Path]::ChangeExtension($path,'records'))
    Write-SharePointCheckpointFile $path $manifest
    return $path
}
function Test-SharePointObservedUtc {
    param($Value)
    [datetimeoffset]$instant = [datetimeoffset]::MinValue
    return ([datetimeoffset]::TryParseExact([string]$Value,"yyyy-MM-dd HH:mm:ss.fffffff'Z'",[Globalization.CultureInfo]::InvariantCulture,
        [Globalization.DateTimeStyles]::AssumeUniversal,[ref]$instant) -and $instant.Offset.Ticks -eq 0)
}
function Import-SharePointSnapshot {
    param([string]$Path)
    $path = (Resolve-Path -LiteralPath $Path -ErrorAction Stop).ProviderPath
    $manifest = Read-SharePointCheckpointFile $path
    if ($manifest.SchemaVersion -ne 1 -or $manifest.Service -cne 'SharePoint' -or $manifest.TenantKey -cne (Get-ToolkitTenantKey) -or
        -not (Test-ToolkitGuid $manifest.CaptureId) -or [IO.Path]::GetFileName($path) -cne "SharePointSnapshot-v1-$($manifest.CaptureId).manifest.json" -or
        $manifest.Scope -cnotin @('All','SharePoint','OneDrive','Explicit') -or $manifest.InventoryComplete -isnot [bool] -or
        ($manifest.Scope -eq 'Explicit' -and $manifest.InventoryComplete) -or $manifest.Complete -isnot [bool] -or
        -not (Test-SharePointObservedUtc $manifest.StartedAtUtc) -or -not (Test-SharePointObservedUtc $manifest.InventoryLoadedAtUtc) -or
        $null -eq $manifest.Targets -or $manifest.Targets -isnot [array] -or $manifest.Targets.Count -ne $manifest.ExpectedCount) {
        throw 'Invalid or incompatible snapshot manifest (check schema, endpoint, filename and scope).'
    }
    $recordsDirectory = [IO.Path]::ChangeExtension($path,'records')
    if (-not [IO.Directory]::Exists($recordsDirectory)) { throw 'The snapshot is missing its companion manifest.records directory.' }
    $records = @{}
    $targets = @{}
    $fields = @(Get-SharePointSnapshotFields)
    for ($index=0; $index -lt $manifest.Targets.Count; $index++) {
        $target = $manifest.Targets[$index]
        $url = ConvertTo-CanonicalSharePointSiteUrl $target.Url
        if (-not $url -or $url -cne $target.Url -or $targets.ContainsKey($url) -or
            ($manifest.Scope -eq 'OneDrive' -and $target.SiteType -ne 'OneDrive') -or
            ($manifest.Scope -eq 'SharePoint' -and ($target.SiteType -eq 'OneDrive' -or -not $target.SiteType)) -or
            ($manifest.Scope -eq 'Explicit' -and $target.SiteType)) { throw 'Snapshot scope contains an invalid or duplicate target.' }
        $targets[$url] = $target
        $file = Join-Path $recordsDirectory ('{0:D8}.json' -f $index)
        if (-not [IO.File]::Exists($file)) { continue }
        $record = Read-SharePointCheckpointFile $file
        if ($record.CaptureId -cne $manifest.CaptureId -or $record.Url -cne $url -or
            ($record.SiteId -and -not (Test-ToolkitGuid $record.SiteId)) -or
            $record.Status -cnotin @('Complete','Partial','Unavailable') -or
            -not (Test-SharePointObservedUtc $record.ObservedAtUtc) -or
            @($record.Settings.PSObject.Properties.Name).Count -ne $fields.Count) {
            throw 'Invalid record in snapshot checkpoint. Do not resume or compare this capture.'
        }
        foreach ($field in $fields) {
            if (-not $record.Settings.PSObject.Properties[$field]) { throw 'Snapshot settings schema does not match the capture version.' }
            $v = $record.Settings.$field
            if ($null -ne $v -and $v -isnot [string] -and $v -isnot [ValueType]) { throw 'Snapshot field is not a scalar value.' }
        }
        $records[$url] = $record
    }
    if ($manifest.Complete -and $records.Count -ne $manifest.ExpectedCount) { throw 'A complete snapshot is missing checkpoint records.' }
    return [pscustomobject]@{ Manifest=$manifest; Path=$path; RecordsDirectory=$recordsDirectory; Targets=$targets; Records=$records }
}
function Get-SharePointSnapshotSiteRecord {
    param($Target,[string]$CaptureId)
    $fields = @(Get-SharePointSnapshotFields)
    $settings = [ordered]@{}
    foreach ($field in $fields) { $settings[$field] = $null }
    $record = [pscustomobject][ordered]@{
        CaptureId=$CaptureId; Url=$Target.Url; SiteId=''; ExpectedSiteType=$Target.SiteType
        Status='Unavailable'; Reason=''; ObservedAtUtc=''; Settings=[pscustomobject]$settings
    }
    try {
        $site = Get-LiveSharePointSite -Url $Target.Url -NoCacheUpdate
        $record.SiteId = Get-SharePointStableSiteId $site
        foreach ($field in $fields) {
            $value = Get-SafeProperty $site $field
            switch ($field) {
                'SiteType' { $value = Get-SharePointSiteType $site }
                'Owner' { if ($null -ne $value) { $value = Get-NormalizedSharePointLogin $value } }
                'CustomScriptState' {
                    $value = Get-SharePointCustomScriptState $site
                    if ($value -eq 'Unknown') { $value = $null }
                }
                { $_ -in @('SharingAllowedDomainList','SharingBlockedDomainList') } {
                    $property = $site.PSObject.Properties[$field]
                    # Keep a returned empty list distinct from a field not exposed at all.
                    $value = if ($property -and $null -ne $property.Value) { ConvertTo-SharePointDomainSet @($property.Value | Where-Object { $null -ne $_ }) }
                }
                { $_ -in @('StorageQuota','StorageUsageCurrent','StorageQuotaWarningLevel','AnonymousLinkExpirationInDays') } {
                    [long]$units = 0
                    $value = if ($null -ne $value -and [long]::TryParse([string]$value,[ref]$units)) { $units }
                }
                default { if ($null -ne $value) { $value = ConvertTo-PlainString $value } }
            }
            $record.Settings.$field = $value
        }
        $missing = @($fields | Where-Object { $null -eq $record.Settings.$_ })
        $record.Status = if ($missing.Count) { 'Partial' } else { 'Complete' }
        if ($missing.Count) { $record.Reason = 'Not returned: ' + ($missing -join ', ') }
    }
    catch {
        if ($_.Exception -is [OperationCanceledException] -or (Test-ToolkitNavigationException $_)) { throw }
        $record.Reason = Protect-EvidenceError (Get-ExceptionText $_)
    }
    $record.ObservedAtUtc = Format-SharePointSnapshotUtc
    return $record
}
function Export-SharePointSnapshotData {
    param($Snapshot)
    $manifest = $Snapshot.Manifest
    $fields = @(Get-SharePointSnapshotFields)
    $rows = @(foreach ($target in $manifest.Targets) {
        $record = $Snapshot.Records[$target.Url]
        if (-not $record) { continue }
        $row = [ordered]@{
            SchemaVersion=$manifest.SchemaVersion; Service=$manifest.Service; TenantKey=$manifest.TenantKey; CaptureId=$manifest.CaptureId
            Scope=$manifest.Scope; ScopeComplete=$manifest.Complete; Url=$record.Url; SiteId=$record.SiteId
            CollectionStatus=$record.Status; Error=$record.Reason; ObservedAtUtc=$record.ObservedAtUtc
            ObservedAtLocal=([datetimeoffset]$record.ObservedAtUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz')
        }
        foreach ($field in $fields) { $row[$field] = $record.Settings.$field }
        [pscustomobject]$row
    })
    $path = Get-ToolkitExportPath "SharePointSnapshot-Data-$($manifest.CaptureId)"
    Export-ToolkitEvidenceCsv -LiteralPath $path -Rows $rows -Columns (@('SchemaVersion','Service','TenantKey','CaptureId','Scope','ScopeComplete',
        'Url','SiteId','CollectionStatus','Error','ObservedAtUtc','ObservedAtLocal') + $fields)
    Write-Host ("Snapshot data: {0}" -f $path)
    return $path
}
function Update-SharePointSnapshot {
    param([string]$Path, [switch]$RetryFailed)
    $snapshot = Import-SharePointSnapshot $Path
    $manifest = $snapshot.Manifest
    # One writer per checkpoint. The OS releases this lock even if PowerShell is interrupted.
    $lockFile = Join-Path $snapshot.RecordsDirectory 'capture.lock'
    $handle = [IO.File]::Open($lockFile,[IO.FileMode]::OpenOrCreate,[IO.FileAccess]::ReadWrite,[IO.FileShare]::None)
    try {
        # Reload under the lock in case a different process finished before we acquired it.
        $snapshot = Import-SharePointSnapshot $Path
        $manifest = $snapshot.Manifest
        try {
            for ($index=0; $index -lt $manifest.Targets.Count; $index++) {
                $target = $manifest.Targets[$index]
                $old = $snapshot.Records[$target.Url]
                if ($old -and ($old.Status -ne 'Unavailable' -or -not $RetryFailed)) { continue }
                Write-Progress -Activity 'Reading exact site settings' -Status $target.Url `
                    -PercentComplete (100 * $index / [math]::Max(1,$manifest.ExpectedCount))
                $record = Get-SharePointSnapshotSiteRecord $target $manifest.CaptureId
                Write-SharePointCheckpointFile (Join-Path $snapshot.RecordsDirectory ('{0:D8}.json' -f $index)) $record
                $snapshot.Records[$target.Url] = $record
            }
        }
        finally {
            Write-Progress -Activity 'Reading exact site settings' -Completed
            $manifest.RecordedCount = $snapshot.Records.Count
            $manifest.FailedCount = @($snapshot.Records.Values | Where-Object Status -eq 'Unavailable').Count
            $manifest.SuccessfulCount = $manifest.RecordedCount - $manifest.FailedCount
            $manifest.Complete = $manifest.RecordedCount -eq $manifest.ExpectedCount
            Write-SharePointCheckpointFile $snapshot.Path $manifest
        }
    }
    finally { $handle.Dispose() }
    Write-Host ("Capture {0}: {1}/{2} recorded; {3} site read(s) unavailable." -f $manifest.CaptureId,$manifest.RecordedCount,$manifest.ExpectedCount,$manifest.FailedCount)
    return $snapshot
}
function Compare-SharePointSnapshots {
    param($Previous,$Current)
    if ($Previous.Manifest.SchemaVersion -ne 1 -or $Current.Manifest.SchemaVersion -ne 1 -or
        $Previous.Manifest.Service -cne 'SharePoint' -or $Current.Manifest.Service -cne 'SharePoint' -or
        -not $Previous.Manifest.TenantKey -or $Previous.Manifest.TenantKey -cne $Current.Manifest.TenantKey) {
        throw 'Cannot compare snapshots from different tenants or incompatible schemas.'
    }
    $previousIds = @{}; $currentIds = @{}; $paired = @{}
    foreach ($entry in $Previous.Records.Values) {
        if ($entry.SiteId) {
            if ($previousIds.ContainsKey($entry.SiteId)) { throw 'Previous snapshot contains duplicate stable site IDs.' }
            $previousIds[$entry.SiteId] = $entry.Url
        }
    }
    foreach ($entry in $Current.Records.Values) {
        if ($entry.SiteId) {
            if ($currentIds.ContainsKey($entry.SiteId)) { throw 'Current snapshot contains duplicate stable site IDs.' }
            $currentIds[$entry.SiteId] = $entry.Url
        }
    }
    $pairs = @(foreach ($url in @($Previous.Targets.Keys | Sort-Object)) {
        $before = $Previous.Records[$url]
        $afterUrl = if ($before -and $before.SiteId -and $currentIds.ContainsKey($before.SiteId)) { $currentIds[$before.SiteId] } else { $url }
        $after = $Current.Records[$afterUrl]
        $expected = $Current.Targets.ContainsKey($afterUrl)
        if ($before -and $after -and $before.SiteId -and $after.SiteId -and $before.SiteId -ine $after.SiteId) {
            [pscustomobject]@{ PreviousUrl=$url; CurrentUrl=''; Before=$before; After=$null; BaseStatus='Unavailable'; Reason='The old URL now has a different stable site ID.' }
            continue
        }
        if ($expected) { $paired[$afterUrl] = $true }
        $reason = ''
        $status = if ($expected) {
            if (-not $before -or -not $after -or $before.Status -eq 'Unavailable' -or $after.Status -eq 'Unavailable') { 'Unavailable' } else { 'ObservedBoth' }
        }
        else {
            $siteType = if ($before -and $before.Settings.SiteType) { $before.Settings.SiteType } else { $Previous.Targets[$url].SiteType }
            if ($Current.Manifest.Scope -eq 'Explicit' -or ($siteType -eq 'OneDrive' -and $Current.Manifest.Scope -eq 'SharePoint') -or
                ($siteType -and $siteType -ne 'OneDrive' -and $Current.Manifest.Scope -eq 'OneDrive')) { 'NotInCurrentScope' }
            elseif ($Current.Manifest.InventoryComplete -and ($siteType -or $Current.Manifest.Scope -eq 'All')) { 'MissingFromInventory' }
            else { 'Unavailable' }
        }
        if ($status -eq 'Unavailable') { $reason = 'Previous or current settings were unreadable or not yet recorded.' }
        elseif ($status -eq 'MissingFromInventory') { $reason = 'Not listed in the fresh scoped inventory; this is not evidence of deletion.' }
        [pscustomobject]@{ PreviousUrl=$url; CurrentUrl=$(if ($expected) { $afterUrl }); Before=$before; After=$after; BaseStatus=$status; Reason=$reason }
    }
    foreach ($url in @($Current.Targets.Keys | Sort-Object)) {
        if ($paired.ContainsKey($url)) { continue }
        $record = $Current.Records[$url]
        $status = if ($record -and $record.Status -ne 'Unavailable') { 'NewlyObserved' } else { 'Unavailable' }
        [pscustomobject]@{ PreviousUrl=''; CurrentUrl=$url; Before=$null; After=$record; BaseStatus=$status; Reason='No compatible previous observation; not evidence of creation.' }
    })
    $differences = New-Object System.Collections.Generic.List[object]
    $coverage = @(foreach ($pair in $pairs) {
        $before = $pair.Before; $after = $pair.After
        $beforeTime = Get-SafeProperty $before 'ObservedAtUtc'
        $afterTime = Get-SafeProperty $after 'ObservedAtUtc'
        $changes = 0; $unknown = 0
        $fields = if ($pair.BaseStatus -eq 'ObservedBoth') { @('Url') + @(Get-SharePointSnapshotFields) } else { @('(site coverage)') }
        foreach ($field in $fields) {
            $a = $null; $b = $null
            if ($field -eq 'Url') { $a = $pair.PreviousUrl; $b = $pair.CurrentUrl }
            elseif ($field -ne '(site coverage)') {
                $a = $before.Settings.$field
                $b = $after.Settings.$field
                if ($field -in @('SharingAllowedDomainList','SharingBlockedDomainList')) {
                    $a = ConvertTo-SharePointDomainSet $a; $b = ConvertTo-SharePointDomainSet $b
                }
            }
            $status = $pair.BaseStatus
            $reason = $pair.Reason
            if ($status -eq 'ObservedBoth') {
                if ($null -eq $a -or $null -eq $b) { $status='Unavailable'; $reason='Setting missing from one or both reads.' }
                elseif ($a -ine $b) { $status='Changed'; $changes++ }
                else { $status='Unchanged' }
            }
            if ($status -eq 'Unavailable') { $unknown++ }
            $differences.Add([pscustomobject][ordered]@{
                PreviousUrl=$pair.PreviousUrl; CurrentUrl=$pair.CurrentUrl; Setting=$field; PreviousValue=$a; CurrentValue=$b
                PreviousObservedAtUtc=$beforeTime; CurrentObservedAtUtc=$afterTime; Status=$status; Reason=$reason
            })
        }
        [pscustomobject][ordered]@{
            PreviousUrl=$pair.PreviousUrl; CurrentUrl=$pair.CurrentUrl; PreviousCaptureId=$Previous.Manifest.CaptureId
            CurrentCaptureId=$Current.Manifest.CaptureId; PreviousScope=$Previous.Manifest.Scope; CurrentScope=$Current.Manifest.Scope
            PreviousComplete=$Previous.Manifest.Complete; CurrentComplete=$Current.Manifest.Complete; PreviousRead=Get-SafeProperty $before 'Status'
            CurrentRead=Get-SafeProperty $after 'Status'; PreviousObservedAtUtc=$beforeTime; CurrentObservedAtUtc=$afterTime
            Status=if ($pair.BaseStatus -ne 'ObservedBoth') { $pair.BaseStatus } elseif ($changes) { 'Changed' } elseif ($unknown) { 'Unavailable' } else { 'Unchanged' }
            ChangedFields=$changes; UnknownFields=$unknown; Reason=$pair.Reason
            PreviousError=Get-SafeProperty $before 'Reason'; CurrentError=Get-SafeProperty $after 'Reason'
        }
    })
    return [pscustomobject]@{ Differences=$differences.ToArray(); Coverage=$coverage }
}
function Read-SharePointSnapshotPath {
    param([string]$Purpose)
    $value = (Read-Host "$Purpose manifest.json path (0 to cancel)").Trim().Trim('"')
    if ($value -eq '00') { Invoke-ToolkitNavigation -Destination SharePointHome }
    if (-not $value -or $value -eq '0') { return }
    return $value
}
function Invoke-SharePointSnapshotCaptureMenu {
    Write-Host '[1] Fresh directory: all sites'
    Write-Host '[2] Fresh directory: SharePoint only'
    Write-Host '[3] Fresh directory: OneDrive only'
    Write-Host '[4] Explicit list of site URLs'
    Write-Host '[5] Resume an existing checkpoint'
    Show-ToolkitNavigationOptions -Service SharePoint
    $scope = switch ((Read-Host 'Selection').Trim()) {
        '1' { 'All' } '2' { 'SharePoint' } '3' { 'OneDrive' } '4' { 'Explicit' } '5' { 'Resume' }
        '0' { return } '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
        default { Write-Warning 'Select a displayed option.'; return }
    }
    if ($scope -eq 'Resume') {
        $path = Read-SharePointSnapshotPath 'Checkpoint to resume'
        if (-not $path) { return }
        $prior = Import-SharePointSnapshot $path
        $failures = @($prior.Records.Values | Where-Object Status -eq 'Unavailable').Count
        $remaining = $prior.Manifest.ExpectedCount - $prior.Records.Count
        Write-Host ("Frozen scope: {0} | source: {1} at {2} | {3} not yet read; {4} failed reads." -f $prior.Manifest.Scope,$prior.Manifest.InventorySource,
            ([datetimeoffset]$prior.Manifest.InventoryLoadedAtUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz'),$remaining,$failures)
        $retry = $failures -gt 0 -and (Confirm-Action -Prompt 'Retry failed reads as well as any unread targets?' -Default No)
        if (($remaining -gt 0 -or $retry) -and -not (Confirm-Action -Prompt "Resume this frozen scope; up to $($remaining + $(if ($retry) { $failures } else { 0 })) exact site reads (plus retries)?" -Default No)) { return }
        $capture = Update-SharePointSnapshot -Path $path -RetryFailed:$retry
    }
    else {
        $urls = @()
        if ($scope -eq 'Explicit') {
            $inputText = (Read-Host 'Enter complete site URLs separated by commas (0 to cancel)').Trim()
            if (-not $inputText -or $inputText -eq '0') { return }
            if ($inputText -eq '00') { Invoke-ToolkitNavigation -Destination SharePointHome }
            $urls = @($inputText -split ',')
        }
        elseif (-not (Confirm-Action -Prompt 'Enumerate the tenant site directory fresh, before selecting the exact reads?' -Default No)) { return }
        $inventory = Get-SharePointSnapshotTargets $scope $urls
        Write-Host ("Scope: {0} | source: {1} at {2} | estimated exact reads: {3:N0} (before retries)." -f $scope,$inventory.Source,
            ([datetimeoffset]$inventory.LoadedAtUtc).ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz'),$inventory.Targets.Count)
        if (-not (Confirm-Action -Prompt 'Start this checkpointed read-only capture?' -Default No)) { return }
        $path = New-SharePointSnapshot $scope $inventory
        Write-Host ("Manifest: {0} (keep its .records folder alongside it)" -f $path)
        $capture = Update-SharePointSnapshot $path
    }
    Export-SharePointSnapshotData $capture | Out-Null
    Write-Host 'Site configuration is not evidence of actual sharing activity.'
}
function Invoke-SharePointSnapshotCompareMenu {
    $leftPath = Read-SharePointSnapshotPath 'Previous snapshot'
    if (-not $leftPath) { return }
    $rightPath = Read-SharePointSnapshotPath 'Current snapshot'
    if (-not $rightPath) { return }
    $left = Import-SharePointSnapshot $leftPath
    $right = Import-SharePointSnapshot $rightPath
    $result = Compare-SharePointSnapshots $left $right
    $changes = @($result.Differences | Where-Object Status -ne 'Unchanged')
    $result.Coverage | Group-Object Status | Format-Table Count, Name -AutoSize | Out-Host
    $changes | Select-Object -First 50 | Format-Table PreviousUrl,CurrentUrl,Setting,PreviousValue,CurrentValue,Status -Wrap | Out-Host
    if ($changes.Count -gt 50) { Write-Host 'Showing up to 50 rows; export the full differences and coverage.' }
    Write-Host 'Absent, excluded or unreadable sites do not establish deletion.'
    if (Confirm-Action -Prompt 'Export separate differences and coverage CSVs?' -Default No) {
        $runId = [guid]::NewGuid().ToString()
        $path = Get-ToolkitExportPath "SharePointSnapshot-Differences-$runId"
        Export-ToolkitEvidenceCsv -LiteralPath $path -Rows $changes -Columns @('PreviousUrl','CurrentUrl','Setting','PreviousValue','CurrentValue',
            'PreviousObservedAtUtc','CurrentObservedAtUtc','Status','Reason')
        $coverage = Get-ToolkitExportPath "SharePointSnapshot-Coverage-$runId"
        Export-ToolkitEvidenceCsv -LiteralPath $coverage -Rows $result.Coverage -Columns @('PreviousUrl','CurrentUrl','PreviousCaptureId',
            'CurrentCaptureId','PreviousScope','CurrentScope','PreviousComplete','CurrentComplete','PreviousRead','CurrentRead','PreviousObservedAtUtc',
            'CurrentObservedAtUtc','Status','ChangedFields','UnknownFields','Reason','PreviousError','CurrentError')
        Write-Host ("Differences: {0}; coverage: {1}" -f $path,$coverage)
    }
}
function Get-SharePointCustomScriptHistory {
    $tenant = Get-ToolkitTenantKey
    if (-not (Test-Path -LiteralPath $script:AuditDirectory -PathType Container)) { return }
    $header = 'TimestampLocal,TimestampUtc,ToolVersion,Administrator,WindowsUser,TenantId,TenantEndpoint,Action,TargetType,TargetDisplayName,TargetIdentity,TargetObjectId,TargetSearchText,SubjectDisplayName,SubjectIdentity,SubjectObjectId,SubjectType,SubjectSearchText,Permission,PreviousState,RequestedState,Result,Verified,CorrelationId,Details,ErrorMessage'
    $latest = @{}
    foreach ($file in @(Get-ChildItem -LiteralPath $script:AuditDirectory -File -Filter 'M365-SharePointAdmin-Audit-v2-*.csv' | Sort-Object Name)) {
        $actualHeader = [string](Get-Content -LiteralPath $file.FullName -TotalCount 1)
        if ($actualHeader.Replace('"','') -cne $header) { continue }
        foreach ($row in @(Import-Csv -LiteralPath $file.FullName -Encoding UTF8)) {
            if ($row.Action -cne 'SetSharePointCustomScriptState' -or
                (ConvertTo-CanonicalSharePointSiteUrl $row.TenantEndpoint) -cne $tenant -or $row.RequestedState -cnotin @('Allowed','Blocked')) { continue }
            $url = ConvertTo-CanonicalSharePointSiteUrl $row.TargetIdentity
            [datetimeoffset]$when = [datetimeoffset]::MinValue
            if (-not $url -or -not [datetimeoffset]::TryParseExact($row.TimestampUtc, 'yyyy-MM-dd HH:mm:ssZ',
                [Globalization.CultureInfo]::InvariantCulture,[Globalization.DateTimeStyles]::AssumeUniversal,[ref]$when)) { continue }
            if (-not $latest.ContainsKey($url) -or $latest[$url].RecordedAtUtc -le $when) {
                $latest[$url] = [pscustomobject]@{ Url=$url; RequestedState=$row.RequestedState; RecordedResult=$row.Result; RecordedAtUtc=$when }
            }
        }
    }
    return @($latest.Values | Sort-Object Url)
}
function Get-SharePointCustomScriptReview {
    param([AllowEmptyCollection()][object[]]$History)
    foreach ($entry in $History) {
        $status = 'Unknown'; $reason = ''
        try {
            $site = Get-LiveSharePointSite -Url $entry.Url -NoCacheUpdate
            $status = Get-SharePointCustomScriptState $site
            if ($status -eq 'Unknown') { $reason = 'The exact site read did not expose the custom-script state.' }
        }
        catch { $reason = Protect-EvidenceError (Get-ExceptionText $_) }
        [pscustomobject][ordered]@{
            TenantEndpoint=Get-ToolkitTenantKey; Url=$entry.Url; LastRecordedRequest=$entry.RequestedState; LastRecordedResult=$entry.RecordedResult
            LastRecordedAtUtc=$entry.RecordedAtUtc.ToUniversalTime().ToString('o')
            LastRecordedAtLocal=$entry.RecordedAtUtc.ToLocalTime().ToString('yyyy-MM-dd HH:mm:ss zzz')
            LiveState=$status; ObservedAtUtc=[datetime]::UtcNow.ToString('o')
            ObservedAtLocal=[datetimeoffset]::Now.ToString('yyyy-MM-dd HH:mm:ss zzz'); Reason=$reason
        }
    }
}
function Invoke-SharePointCustomScriptReview {
    $history = @(Get-SharePointCustomScriptHistory)
    Write-Host 'Scope: matching SharePoint audit v2 files under this output root, not tenant-wide history.'
    Write-Host 'Microsoft resets Allowed within 24 hours. This is an upper bound, not a countdown. This report never changes settings.'
    if (-not $history.Count) { Write-Host 'No matching local history for the connected endpoint.'; return }
    if (-not (Confirm-Action -Prompt "Read live custom-script settings for $($history.Count) site(s) in this local history?" -Default No)) { return }
    $rows = @(Get-SharePointCustomScriptReview $history)
    $rows | Format-Table Url,LastRecordedRequest,LastRecordedAtLocal,LiveState,ObservedAtLocal,Reason -Wrap | Out-Host
    if (Confirm-Action -Prompt 'Export these current observations and local history references?' -Default No) {
        Export-BulkSharePointRows -Rows $rows -Prefix 'SharePointCustomScriptReview' | Out-Null
    }
}
function Invoke-SharePointReportsMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'SharePoint reports and tenant configuration' -ForegroundColor Cyan
        Write-Host '[1] View tenant configuration'
        Write-Host '[2] Export cached SharePoint and OneDrive inventory to CSV'
        Write-Host '[3] Export live site-sharing configuration to CSV'
        Write-Host '[4] Capture or resume a site snapshot'
        Write-Host '[5] Compare two snapshots'
        Write-Host '[6] Review custom-script windows'
        Show-ToolkitNavigationOptions -Service SharePoint -BackLabel 'SharePoint Online administration'
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Show-SharePointTenantConfiguration }
            '2' { Export-SharePointSiteInventory }
            '3' { Export-SharePointSharingReport }
            '4' { Invoke-SharePointSnapshotCaptureMenu }
            '5' { Invoke-SharePointSnapshotCompareMenu }
            '6' { Invoke-SharePointCustomScriptReview }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
            default { Write-Warning 'Enter a number from 0 through 6.' }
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

    $path = Get-ToolkitExportPath $Prefix
    @($Rows) | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8 -ErrorAction Stop
    Write-Host ("CSV created: {0}" -f $path) -ForegroundColor Green
    return $path
}
function Resolve-BulkSharePointSiteTarget {
    param([Parameter(Mandatory = $true)][string]$Url)

    $key = ConvertTo-CanonicalSharePointSiteUrl $Url
    if (-not $key) {
        throw 'SiteUrl must be one complete HTTPS SharePoint or OneDrive URL.'
    }
    $site = Get-LiveSharePointSite -Url $Url.TrimEnd('/') -NoCacheUpdate
    if ((ConvertTo-CanonicalSharePointSiteUrl (Get-SafeProperty $site 'Url')) -ne $key) { throw 'The exact site was not returned.' }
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
            if ($upn -notmatch '^[^@\s|,]+@[^@\s|,]+\.[^@\s|,]+$') { throw 'UserPrincipalName must be a complete user principal name.' }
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
    $batch = New-ToolkitBatch
    if (-not $batch) { return }

    $results = New-Object System.Collections.ArrayList
    $retry = New-Object System.Collections.Generic.List[object]
    foreach ($plan in $plans) {
        $enabled = $plan.Action -eq 'Add'
        $requested = if ($enabled) { 'Enabled' } else { 'Disabled' }
        $previous = if ($plan.CurrentState -eq 'Administrator') { 'Enabled' } else { 'Disabled' }
        try {
            if ($plan.Status -eq 'Ready') {
                $outcome = Set-SharePointSiteAdministratorSafe -Target $plan.SiteTarget -User $plan.UserTarget `
                    -Enabled $enabled -SkipConfirmation -DeferAudit
            }
            else {
                $observed = if (Test-SharePointSiteAdministrator $plan.SiteTarget $plan.UserTarget.Identity) { 'Enabled' } else { 'Disabled' }
                $outcome = if ($observed -eq $requested) { New-SharePointChangeOutcome $previous $requested $observed $null 'NoChange' }
                    else { New-SharePointChangeOutcome $previous $requested $observed $null 'NotAttempted' 'The no-change row drifted; run a new preview.' }
            }
        }
        catch { $outcome = New-SharePointChangeOutcome $previous $requested $null $false 'Failed' (Get-ExceptionText $_) }
        Add-ToolkitBatchStep -Batch $batch -RowNumber $plan.RowNumber -Operation 'SharePointSiteAdmins' -Step 'SiteAdministrator' `
            -Target $plan.SiteTarget -Subject $plan.UserTarget -Outcome $outcome -AuditAction 'SetSharePointSiteAdministrator'
        $row = [pscustomobject][ordered]@{
            RowNumber = $plan.RowNumber; SiteUrl = $plan.SiteUrl; UserPrincipalName = $plan.UserPrincipalName
            Action = $plan.Action; Status = $outcome.Result; Message = Protect-EvidenceError $outcome.Reason
            Verified = $outcome.Verified; CorrelationId = $outcome.CorrelationId; BatchId = $batch.Id
        }
        [void]$results.Add($row)
        if ($outcome.RetryEligible -and $outcome.WriteAccepted -eq $false) { $retry.Add($row) }
    }
    Export-ToolkitBatch $batch
    $resultPath = Export-BulkSharePointRows -Rows @($results) -Prefix 'BulkSharePointSiteAdmins-Results'
    if ($retry.Count -gt 0) {
        $retryPath = Export-BulkSharePointRows -Rows @($retry | Select-Object SiteUrl, UserPrincipalName, Action) -Prefix 'BulkSharePointSiteAdmins-Retry'
        Write-Warning ("{0} definitively rejected change(s) may go through a new preflight. Retry CSV: {1}" -f $retry.Count, $retryPath)
    }
    $results | Group-Object Status | Format-Table Name,Count -AutoSize | Out-Host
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
            Status = 'Ready'; Message = ''; SiteTarget = $null; QuotaMB = [int64]0; WarningValue = 0; PreviousState = $null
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
            $site = $target.Raw
            $modeInfo = Get-SharePointStorageQuotaMode -Site $site
            if ($modeInfo.Mode -match '^(?i:Automatic)$') {
                throw 'This site reports automatic storage management. Per-site quota changes are blocked.'
            }
            $usedText = Get-SafeProperty $site 'StorageUsageCurrent'
            if ($null -eq $usedText) { throw 'Current storage usage is unavailable.' }
            $used = [int64]$usedText
            if ($quotaMB -le $used) {
                throw ("Requested quota must exceed current usage of {0:N2} GB." -f ($used / 1024))
            }
            $warningMB = [int64][math]::Floor($quotaMB * ($warning / 100))
            $plan.PreviousState = Get-SharePointQuotaState $site
            $currentPair = $plan.PreviousState -split '\|'
            $currentQuota = [int64]$currentPair[0]
            $currentWarning = [int64]$currentPair[1]
            $plan.SiteTitle = $target.DisplayName
            $plan.SiteTarget = $target
            $plan.QuotaMB = $quotaMB
            $plan.WarningValue = $warning
            $plan.CurrentUsageGB = [math]::Round($used / 1024, 2)
            $plan.CurrentQuotaGB = [math]::Round($currentQuota / 1024, 2)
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
    $batch = New-ToolkitBatch
    if (-not $batch) { return }

    $results = New-Object System.Collections.ArrayList
    $retry = New-Object System.Collections.Generic.List[object]
    foreach ($plan in $plans) {
        $requested = '{0}|{1}' -f $plan.QuotaMB, [int64][math]::Floor($plan.QuotaMB * ($plan.WarningValue / 100))
        try {
            if ($plan.Status -eq 'Ready') {
                $outcome = Set-SharePointStorageQuotaSafe -Target $plan.SiteTarget -QuotaMB $plan.QuotaMB `
                    -WarningPercent $plan.WarningValue -SkipConfirmation -DeferAudit
            }
            else {
                $observed = Get-SharePointQuotaState (Get-LiveSharePointSite -Url $plan.SiteTarget.Identity -NoCacheUpdate)
                $outcome = if ($observed -eq $requested) { New-SharePointChangeOutcome $plan.PreviousState $requested $observed $null 'NoChange' }
                    else { New-SharePointChangeOutcome $plan.PreviousState $requested $observed $null 'NotAttempted' 'The no-change row drifted; run a new preview.' }
            }
        }
        catch { $outcome = New-SharePointChangeOutcome $plan.PreviousState $requested $null $false 'Failed' (Get-ExceptionText $_) }
        Add-ToolkitBatchStep -Batch $batch -RowNumber $plan.RowNumber -Operation 'SharePointStorageQuota' -Step 'StorageQuotaMB' `
            -Target $plan.SiteTarget -Outcome $outcome -AuditAction 'SetSharePointStorageQuota'
        $row = [pscustomobject][ordered]@{
            RowNumber = $plan.RowNumber; SiteUrl = $plan.SiteUrl; StorageQuotaGB = $plan.StorageQuotaGB
            WarningPercent = $plan.WarningPercent; Status = $outcome.Result; Message = Protect-EvidenceError $outcome.Reason
            Verified = $outcome.Verified; CorrelationId = $outcome.CorrelationId; BatchId = $batch.Id
        }
        [void]$results.Add($row)
        if ($outcome.RetryEligible -and $outcome.WriteAccepted -eq $false) { $retry.Add($row) }
    }
    Export-ToolkitBatch $batch
    $resultPath = Export-BulkSharePointRows -Rows @($results) -Prefix 'BulkSharePointStorageQuota-Results'
    if ($retry.Count -gt 0) {
        $retryPath = Export-BulkSharePointRows -Rows @($retry | Select-Object SiteUrl, StorageQuotaGB, WarningPercent) -Prefix 'BulkSharePointStorageQuota-Retry'
        Write-Warning ("{0} definitively rejected change(s) may go through a new preflight. Retry CSV: {1}" -f $retry.Count, $retryPath)
    }
    $results | Group-Object Status | Format-Table Name,Count -AutoSize | Out-Host
    Write-Host ("Bulk SharePoint storage processing finished. Results: {0}" -f $resultPath) -ForegroundColor Green
}
function Invoke-BulkSharePointOperationsMenu {
    while ($true) {
        Write-Host ''
        Write-Host 'Bulk SharePoint CSV operations' -ForegroundColor Cyan
        Write-Host '[1] Import site-administrator changes from CSV'
        Write-Host '[2] Import site storage quota changes from CSV'
        Write-Host '[3] Recheck previous batch (read-only)'
        Show-ToolkitNavigationOptions -Service SharePoint -BackLabel 'SharePoint Online administration'
        switch ((Read-Host 'Selection').Trim()) {
            '1' { Invoke-BulkSharePointAdminChanges }
            '2' { Invoke-BulkSharePointStorageQuotaChanges }
            '3' { Invoke-ToolkitBatchRecheckMenu }
            '0' { return }
            '00' { Invoke-ToolkitNavigation -Destination SharePointHome }
            default { Write-Warning 'Enter 0, 1, 2, or 3.' }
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
    if (-not $QuickLookup -and -not $script:SharePointSiteCache -and -not (Initialize-SharePointSiteDirectory)) { return }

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
    if ($QuickLookup -and -not $RefreshCache) { Write-Host 'Quick lookup: SharePoint and OneDrive site directory deferred until needed.' }
    elseif (-not (Initialize-StandaloneSharePointSiteDirectory)) { return }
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
