#Requires -Version 5.1
[CmdletBinding()]
param(
    [ValidateSet('Exchange','Teams','SharePoint','All')][string]$Service = 'All',
    [ValidateSet('A','B','C','D','E','All')][string]$Package = 'All'
)

Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
$repository = Split-Path -Parent $PSScriptRoot
$oldModulePath = $env:PSModulePath
$scratch = Join-Path ([IO.Path]::GetTempPath()) ('toolkit-offline-' + [guid]::NewGuid().ToString('N'))
$script:passed = 0
$script:failed = 0
$script:caseStatuses = @{}

function Assert-Equal {
    param($Expected, $Actual, [string]$Because)
    if ($null -eq $Expected) { if ($null -eq $Actual) { return } }
    elseif ($null -ne $Actual -and $Expected -ceq $Actual) { return }
    throw "Expected <$Expected>, got <$Actual>. $Because"
}
function Assert-Throws {
    param([scriptblock]$Body, [string]$Pattern)
    try { & $Body | Out-Null }
    catch {
        if (($_ | Out-String) -match $Pattern) { return }
        throw
    }
    throw "Expected an error matching '$Pattern'."
}
function Read-Host {
    param([string]$Prompt)
    if ($Prompt -like 'Optional ticket reference*') { return 'SYNTH-42' }
    throw "Unexpected input prompt: $Prompt"
}
function Start-Sleep {
    param([double]$Seconds = 0, [int]$Milliseconds = 0)
    $script:clock = $script:clock.AddSeconds($Seconds).AddMilliseconds($Milliseconds)
    $script:sleepCalls++
}
function Get-Date {
    param([string]$Format, [datetime]$Date = $script:clock)
    if ($Format) { return $Date.ToString($Format) }
    return $Date
}
function Assert-BatchAuditRoundTrip {
    param($Ledger)
    $audit = @(Import-Csv -LiteralPath $script:AuditPath)
    foreach ($step in $Ledger) {
        $records = @($audit | Where-Object CorrelationId -eq $step.CorrelationId)
        Assert-Equal 1 $records.Count 'Exactly one audit per step'
        Assert-Equal $step.Result $records[0].Result
        Assert-Equal $step.Verified $records[0].Verified
        Assert-Equal $true ($records[0].Details -like "BatchId=$($step.BatchId);RowNumber=$($step.RowNumber);Step=$($step.Step)*")
        Assert-Equal 'SYNTH-42' $step.TicketRef
    }
}
function Test-StandaloneMissingModuleAndProfile {
    param([string]$Name, [string]$Module)
    $launcher = Join-Path $OutputRoot 'OfflineProfileLauncher.ps1'
    @'
param($Toolkit,$Module,$Profile,$ExplicitRoot,[switch]$Fresh)
$ErrorActionPreference='Stop'
$env:PSModulePath=Join-Path $PSHOME 'Modules'
if (Get-Module -ListAvailable -Name $Module) { throw 'Expected the service module to be absent in this child.' }
function Read-Host {
    param($Prompt)
    if ($Prompt -notlike "Install $Module*") { throw "Unexpected prompt: $Prompt" }
    return 'N'
}
function Install-Module { throw 'Unexpected install' }
function Connect-ExchangeOnline { throw 'Unexpected sign-in' }
function Connect-MicrosoftTeams { throw 'Unexpected sign-in' }
function Connect-SPOService { throw 'Unexpected sign-in' }
$params = @{ ProfilePath = $Profile; QuickLookup=$true; BulkPreviewOnly=$true }
if ($ExplicitRoot) { $params.OutputRoot = $ExplicitRoot }
if ($Fresh) { $params.Fresh=$true }
if ($Toolkit -like '*SharePoint*' -and $ExplicitRoot) { $params.SharePointAdminUrl='https://explicit-admin.sharepoint.com' }
& $Toolkit @params
'@ | Set-Content -LiteralPath $launcher -Encoding UTF8
    $profilePath = Join-Path $OutputRoot 'offline-profile.psd1'
    "@{ OutputRoot='relative-profile'; SharePointAdminUrl='https://profile-admin.sharepoint.com' }" | Set-Content -LiteralPath $profilePath -Encoding UTF8
    $explicit = Join-Path $OutputRoot 'explicit-root'
    $hostProgram = if ($PSVersionTable.PSEdition -eq 'Desktop') { 'powershell.exe' }
        elseif ([IO.Path]::DirectorySeparatorChar -eq '\') { 'pwsh.exe' } else { 'pwsh' }
    $ps = Join-Path $PSHOME $hostProgram
    $toolkit = Join-Path $repository "M365-$Name-Admin.ps1"
    foreach ($scenario in @('Profile','Override','Fresh')) {
        $args = @('-NoLogo','-NoProfile','-NonInteractive','-File',$launcher,$toolkit,$Module,$profilePath)
        if ($scenario -ne 'Profile') { $args += $explicit }
        if ($scenario -eq 'Fresh') { $args[7] = Join-Path $OutputRoot 'does-not-exist.psd1'; $args += '-Fresh' }
        $text = (& $ps @args | Out-String)
        Assert-Equal 0 $LASTEXITCODE
        Assert-Equal $true ($text -match 'Installation declined') 'Startup reached its own missing-module prompt and exited without sign-in'
        $expected = if ($scenario -eq 'Profile') { Join-Path $OutputRoot 'relative-profile' } else { $explicit }
        Assert-Equal $true $text.Contains($expected)
        if ($Name -eq 'SharePoint') {
            $endpoint = if ($scenario -eq 'Profile') { 'https://profile-admin.sharepoint.com' } else { 'https://explicit-admin.sharepoint.com' }
            Assert-Equal $true $text.Contains($endpoint)
        }
    }
}
function Test-Case {
    param([string]$Id, [scriptblock]$Body)
    if ($Package -ne 'All' -and -not $Id.StartsWith($Package)) { return }
    $script:clock = [datetime]::SpecifyKind([datetime]'2026-01-31T12:00:00', [DateTimeKind]::Utc)
    $script:sleepCalls = 0
    $script:ReadRetryCount = 2
    $script:WriteAttemptCount = 2
    $OutputRoot = Join-Path $scratch "$($script:CurrentService)-$Id"
    $script:AuditDirectory = Join-Path $OutputRoot 'Audit'
    $script:ExportDirectory = Join-Path $OutputRoot 'Exports'
    $script:AuditPath = Join-Path $script:AuditDirectory 'Audit-v2-test.csv'
    $script:Administrator = 'Unknown'
    $script:ConnectionContext = ''
    $script:ToolVersion = '0.0.0-test'
    $script:ToolName = "Offline $($script:CurrentService) fixture"
    $script:ExchangeTenantId = '11111111-0000-0000-0000-111111111111'
    $script:TeamsTenantId = '22222222-0000-0000-0000-222222222222'
    $script:SharePointAdminUrl = 'https://example-tenant-admin.sharepoint.com'
    $script:SharePointConnected = $true
    $BulkPreviewOnly = $false
    $QuickLookup = $false
    $Fresh = $false
    $RefreshCache = $false
    try {
        Initialize-OutputDirectories
        & $Body
        $script:passed++
        if (-not $script:caseStatuses.ContainsKey($Id)) { $script:caseStatuses[$Id] = $true }
        Write-Host "PASS $Id ($($script:CurrentService))" -ForegroundColor Green
    }
    catch {
        $script:failed++
        $script:caseStatuses[$Id] = $false
        Write-Host ("FAIL {0} ({1}): {2}`n{3}" -f $Id, $script:CurrentService, $_, $_.ScriptStackTrace) -ForegroundColor Red
    }
}

try {
    # Only built-in module discovery is permitted. The toolkit entry point and module
    # loading code are never evaluated by the parser-based suite.
    $env:PSModulePath = Join-Path $PSHOME 'Modules'
    foreach ($name in @('Exchange','Teams','SharePoint')) {
        if ($Service -ne 'All' -and $name -ne $Service) { continue }
        & {
            $tokens = $null
            $errors = $null
            $path = Join-Path $repository "M365-$name-Admin.ps1"
            $bytes = [IO.File]::ReadAllBytes($path)
            Assert-Equal '239,187,191' ($bytes[0..2] -join ',') "$name script must retain UTF-8 BOM."
            $ast = [System.Management.Automation.Language.Parser]::ParseFile($path, [ref]$tokens, [ref]$errors)
            if ($errors.Count) { throw ($errors -join "`n") }
            foreach ($statement in $ast.EndBlock.Statements) {
                if ($statement -is [System.Management.Automation.Language.FunctionDefinitionAst]) {
                    . ([scriptblock]::Create($statement.Extent.Text))
                }
            }
            $script:CurrentService = $name
            . (Join-Path $PSScriptRoot "$name.Offline.ps1")
        }
    }
}
finally {
    $env:PSModulePath = $oldModulePath
    if (Test-Path -LiteralPath $scratch -PathType Container) { Remove-Item -LiteralPath $scratch -Recurse -Force }
}
$passedIds = @($script:caseStatuses.Values | Where-Object { $_ }).Count
$failedIds = $script:caseStatuses.Count - $passedIds
if ($script:caseStatuses.Count -eq 0) { throw 'No offline cases were selected.' }
Write-Host "Offline acceptance: $passedIds IDs passed, $failedIds failed; $script:passed fixture groups passed, $script:failed failed."
if ($script:failed) { exit 1 }
