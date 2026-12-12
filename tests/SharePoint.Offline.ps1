function New-SiteFixture {
    param([string]$Path = 'pilot',[string]$Lock = 'Unlock',$Deny = 'Enabled')
    return [pscustomobject]@{
        Url = "https://example-tenant.sharepoint.com/sites/$Path"; Title = "Site $Path"; Template = 'STS#3'
        Owner = 'owner@example.com'; IsPersonalSite = $false; LockState = $Lock; StorageQuotaType = 'Manual'
        StorageUsageCurrent = 128; StorageQuota = 1024; StorageQuotaWarningLevel = 768
        SharingCapability = 'Disabled'; DenyAddAndCustomizePages = $Deny
    }
}
Test-Case A06 {
    $script:SharePointSiteCacheVariableName = 'ToolkitOfflineSharePointA06'
    $script:SharePointSiteCache = [pscustomobject]@{
        LoadedAtUtc = $script:clock.AddDays(-1)
        Sites = @(1..100 | ForEach-Object { ConvertTo-SharePointSiteSummary (New-SiteFixture "site$_") })
    }
    $loadedAt = $script:SharePointSiteCache.LoadedAtUtc
    $fx = @{ Reads = 0; Rebuilds = 0; Fail = $false }
    function Initialize-SharePointSiteExactIndex { $fx.Rebuilds++ }
    function Confirm-Action { param($Prompt,$Default) $true }
    function Get-SPOSite {
        [CmdletBinding()]param($Identity)
        if (-not $Identity) { throw 'Unexpected directory read' }
        $fx.Reads++
        if ($fx.Fail -and $Identity -like '*/site7') { throw 'Access denied' }
        $site = New-SiteFixture ($Identity.Split('/')[-1])
        $site.Title = 'Refreshed'
        $site
    }
    Export-SharePointSharingReport
    Assert-Equal 100 $fx.Reads; Assert-Equal 1 $fx.Rebuilds
    $first = (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'SharePointSharingReport*').FullName
    Assert-Equal 100 @(Import-Csv -LiteralPath $first).Count
    Assert-Equal 'Refreshed' $script:SharePointSiteCache.Sites[6].Title
    $script:SharePointSiteCache.Sites[6].Title = 'Last known'
    $fx.Fail = $true
    $script:clock = $script:clock.AddSeconds(1)
    Export-SharePointSharingReport
    $second = (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'SharePointSharingReport*' | Sort-Object Name | Select-Object -Last 1).FullName
    $rows = @(Import-Csv -LiteralPath $second)
    Assert-Equal 200 $fx.Reads; Assert-Equal 2 $fx.Rebuilds
    Assert-Equal 100 $rows.Count
    Assert-Equal 1 @($rows | Where-Object CollectionStatus -eq 'Failed').Count
    Assert-Equal 'Last known' $script:SharePointSiteCache.Sites[6].Title
    Assert-Equal $loadedAt $script:SharePointSiteCache.LoadedAtUtc
    Assert-Equal 'Partial' @(Import-Csv -LiteralPath $script:AuditPath)[-1].Result
    $script:clock = $script:clock.AddSeconds(1)
    Export-SharePointSharingReport -Sites @($script:SharePointSiteCache.Sites[0])
    Assert-Equal 100 $script:SharePointSiteCache.Sites.Count
    Remove-Variable -Scope Global -Name $script:SharePointSiteCacheVariableName
    Write-Host 'A06 counters: 100 exact reads and one index rebuild per full report; scoped merge preserved 100 cached sites.'
}
Test-Case A09 {
    $script:SharePointSiteCache = $null
    $site = New-SiteFixture
    $fx = @{ Site = $site; AdminWrites = 0; SiteWrites = 0; DenyReadBack = $false }
    $adminPath = Join-Path $OutputRoot 'admin.csv'
    $quotaPath = Join-Path $OutputRoot 'quota.csv'
    [pscustomobject]@{ SiteUrl = $site.Url; UserPrincipalName = 'delegate@example.com'; Action = 'Add' } |
        Export-Csv -LiteralPath $adminPath -NoTypeInformation
    [pscustomobject]@{ SiteUrl = $site.Url; StorageQuotaGB = '2'; WarningPercent = '75' } |
        Export-Csv -LiteralPath $quotaPath -NoTypeInformation
    function Read-BulkCsvPath { param($Purpose) if ($Purpose -like '*administrator*') { $adminPath } else { $quotaPath } }
    function Get-SPOSite { [CmdletBinding()]param($Identity) Assert-Equal $site.Url $Identity; $fx.Site }
    function Get-SPOUser {
        [CmdletBinding()]param($Site,$Limit)
        if ($fx.DenyReadBack -and $fx.AdminWrites -gt 1) { throw 'Access denied reading admins' }
        [pscustomobject]@{ LoginName = 'owner@example.com'; IsSiteAdmin = $true }
    }
    function Set-SPOUser { [CmdletBinding()]param($Site,$LoginName,$IsSiteCollectionAdmin) $fx.AdminWrites++ }
    function Set-SPOSite {
        [CmdletBinding()]param($Identity,$StorageQuota,$StorageQuotaWarningLevel,$LockState,$DenyAddAndCustomizePages)
        $fx.SiteWrites++
    }
    function Confirm-Action { param($Prompt,$Default) $true }
    Invoke-BulkSharePointAdminChanges
    Invoke-BulkSharePointStorageQuotaChanges
    Assert-Equal 1 $fx.AdminWrites; Assert-Equal 1 $fx.SiteWrites
    foreach ($path in @(Get-ChildItem -LiteralPath $script:ExportDirectory -Filter '*-Results*')) {
        Assert-Equal 'PendingPropagation' (Import-Csv -LiteralPath $path.FullName).Status
    }
    Assert-Equal 0 @(Get-ChildItem -LiteralPath $script:ExportDirectory -Filter '*-Retry*').Count
    $target = New-SharePointSiteTarget $site
    $fx.DenyReadBack = $true
    $outcome = Set-SharePointSiteAdministratorSafe $target ([pscustomobject]@{ Identity = 'delegate@example.com' }) $true -SkipConfirmation
    Assert-Equal 'VerificationFailed' $outcome.Result
    Assert-Equal $true $outcome.WriteAccepted
    Assert-Equal $true ($outcome.Reason -match 'Access denied')
    $lockText = Set-SharePointLockStateSafe $target ReadOnly 3>&1 6>&1 | Out-String
    $customText = Set-SharePointCustomScriptStateSafe $target Allowed 3>&1 6>&1 | Out-String
    Assert-Equal $false ($lockText -match 'state verified')
    Assert-Equal $false ($customText -match 'state verified')
    Assert-Equal 3 $fx.SiteWrites
    $audit = @(Import-Csv -LiteralPath $script:AuditPath)
    Assert-Equal 'PendingPropagation,PendingPropagation,VerificationFailed,PendingPropagation,PendingPropagation' (@($audit | ForEach-Object Result) -join ',')
    Write-Host 'A09 counters: five writes, four pending, one accepted/read-back failed, zero retries.'
}
Test-Case D01 {
    $script:SharePointSiteCache = $null
    $fx = @{ Site=New-SiteFixture; Input=(Join-Path $OutputRoot 'input.csv'); Writes=0; Added=$false; Confirm=$false; Reject=$true }
    function Read-BulkCsvPath { param($Purpose) $fx.Input }
    function Confirm-Action { param($Prompt,$Default) $fx.Confirm }
    function Get-SPOSite { [CmdletBinding()]param($Identity) Assert-Equal $fx.Site.Url $Identity; $fx.Site }
    function Get-SPOUser {
        [CmdletBinding()]param($Site,$Limit)
        Assert-Equal $fx.Site.Url $Site
        [pscustomobject]@{ LoginName='i:0#.f|membership|owner@example.com'; IsSiteAdmin=$true }
        if ($fx.Added) { [pscustomobject]@{ LoginName='i:0#.f|membership|test@example.com'; IsSiteAdmin=$true } }
    }
    function Set-SPOUser {
        [CmdletBinding()]param($Site,$LoginName,$IsSiteCollectionAdmin)
        if ($fx.Reject) { throw 'Unexpected write' }
        $fx.Writes++; $fx.Added=$IsSiteCollectionAdmin
    }
    function Set-SPOSite {
        [CmdletBinding()]param($Identity,$StorageQuota,$StorageQuotaWarningLevel)
        if ($fx.Reject) { throw 'Unexpected write' }
        $fx.Writes++; $fx.Site.StorageQuota=$StorageQuota; $fx.Site.StorageQuotaWarningLevel=$StorageQuotaWarningLevel
    }
    $imports = @(
        @{ Command='Invoke-BulkSharePointAdminChanges'; Row=[pscustomobject]@{ SiteUrl=$fx.Site.Url; UserPrincipalName='test@example.com'; Action='Add' } }
        @{ Command='Invoke-BulkSharePointStorageQuotaChanges'; Row=[pscustomobject]@{ SiteUrl=$fx.Site.Url; StorageQuotaGB='2';WarningPercent='75' } }
    )
    foreach ($import in $imports) {
        $import.Row | Export-Csv -LiteralPath $fx.Input -NoTypeInformation
        $count = $fx.Writes
        $fx.Reject=$true; $BulkPreviewOnly=$true
        & $import.Command 6>$null
        $BulkPreviewOnly=$false; $fx.Confirm=$false
        & $import.Command 6>$null
        Assert-Equal $count $fx.Writes
        $fx.Reject=$false; $fx.Confirm=$true
        & $import.Command 6>$null
    }
    $fx.Reject = $true
    $files = @(Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'Batch-Steps-v1*')
    Assert-Equal 2 $files.Count
    $all = @(foreach ($file in $files) {
        $ledger = @(Import-ToolkitBatchLedger $file.FullName)
        $recheck = Import-Csv -LiteralPath (Invoke-ToolkitBatchRecheck $file.FullName -IncludeVerified)
        Assert-Equal 'NowMatches' $recheck.RecheckStatus
        $ledger
    })
    Assert-Equal 2 $fx.Writes; Assert-Equal 2 $all.Count
    Assert-Equal '2048|1536' ($all | Where-Object Step -eq StorageQuotaMB).RequestedValue
    Assert-BatchAuditRoundTrip $all
    Write-Host 'D01 SharePoint counters: 2 import types, 2 ledger steps, 2 mocked apply writes, 0 preview/cancellation/recheck writes.'
}
Test-Case D02 {
    $fx = @{ Reads=0; Sites=@{} }
    $batch = New-ToolkitBatch
    $i = 1
    foreach ($label in @('match','different','denied','replaced','verified')) {
        $i++
        $fixture = New-SiteFixture $label
        $fixture | Add-Member NoteProperty SiteId ([guid]::NewGuid().ToString())
        $fx.Sites[$fixture.Url] = $fixture
        $target = New-SharePointSiteTarget $fixture
        $outcome = if ($label -eq 'verified') { New-SharePointChangeOutcome '2048|1536' '2048|1536' '2048|1536' $null 'NoChange' }
            else { New-SharePointChangeOutcome '1024|768' '2048|1536' '1024|768' $true 'PendingPropagation' 'Synthetic stale read' }
        Add-ToolkitBatchStep $batch $i SharePointStorageQuota StorageQuotaMB $target $null $outcome SetSharePointStorageQuota
        if ($label -eq 'match') { $fixture.StorageQuota=2048; $fixture.StorageQuotaWarningLevel=1536 }
        if ($label -eq 'replaced') { $fixture.SiteId=[guid]::NewGuid().ToString() }
    }
    Export-ToolkitBatch $batch
    $path = (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'Batch-Steps-v1*').FullName
    $original = Get-Content -LiteralPath $path -Raw
    $audit = Get-Content -LiteralPath $script:AuditPath -Raw
    function Get-SPOSite {
        [CmdletBinding()]param($Identity)
        $fx.Reads++
        if ($Identity -like '*/denied') { throw '403 Access denied' }
        if (-not $fx.Sites.ContainsKey($Identity)) { throw 'Unexpected site lookup' }
        $fx.Sites[$Identity]
    }
    $result = Invoke-ToolkitBatchRecheck $path
    Assert-Equal $true ($result -ne $path)
    Assert-Equal 4 $fx.Reads
    $rows = @(Import-Csv -LiteralPath $result)
    Assert-Equal 'NowMatches,StillDifferent,Unavailable,IdentityMismatch' ($rows.RecheckStatus -join ',')
    Assert-Equal $original (Get-Content -LiteralPath $path -Raw)
    Assert-Equal $audit (Get-Content -LiteralPath $script:AuditPath -Raw)
    Assert-Equal 1 @($rows.BatchId | Select-Object -Unique).Count
    Write-Host 'D02 counters: 4 unresolved from 5 steps; 4 exact reads, four distinct recheck statuses; originals unchanged.'
}
Test-Case D03 {
    $fx = @{ Reads=0 }
    function Get-SPOSite { [CmdletBinding()]param($Identity) $fx.Reads++; throw 'Unexpected target query' }
    $batch = New-ToolkitBatch
    $target = New-SharePointSiteTarget (New-SiteFixture)
    foreach ($index in 2..3) {
        $outcome = New-SharePointChangeOutcome '1024|768' '2048|1536' '1024|768' $true 'PendingPropagation' 'Synthetic stale read'
        Add-ToolkitBatchStep $batch $index SharePointStorageQuota StorageQuotaMB $target $null $outcome SetSharePointStorageQuota
    }
    $path = Join-Path $script:ExportDirectory 'fixture.csv'
    foreach ($fixture in @(
        @('TenantKey','https://different-admin.sharepoint.com'), @('Service','Teams'), @('SchemaVersion','2'), @('BatchId',([guid]::NewGuid().ToString())),
        @('Step','Set-SPOSite'), @('TargetIdentity','https://example-tenant.sharepoint.com/sites/pilot?x=y'), @('Requested','"noncanonical"')
    )) {
        $copy = @($batch.Rows.ToArray() | ForEach-Object { $_.PSObject.Copy() })
        $copy[1].($fixture[0]) = $fixture[1]
        $copy | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
        Assert-Throws { Invoke-ToolkitBatchRecheck $path } 'Invalid or mixed|Invalid step'
    }
    $batch.Rows.ToArray() | Export-Csv -LiteralPath $path -NoTypeInformation -Encoding UTF8
    $lines = @(Get-Content -LiteralPath $path)
    $lines[1] += ',"trailing"'
    $lines | Set-Content -LiteralPath $path -Encoding UTF8
    Assert-Throws { Invoke-ToolkitBatchRecheck $path } 'Malformed step-ledger'
    'SiteUrl,Status','not-a-real-site,PendingPropagation' | Set-Content -LiteralPath $path -Encoding UTF8
    Assert-Throws { Invoke-ToolkitBatchRecheck $path } 'not an input'
    Assert-Equal 0 $fx.Reads
    Write-Host 'D03 counters: nine malformed/mixed/legacy ledgers rejected before any target query.'
}
Test-Case D04 {
    $fx = @{ Reads=@(); Interrupt=$true; Denied=$false }
    function Get-SPOSite {
        [CmdletBinding()]param($Identity)
        if (-not $Identity) { throw 'Unexpected full inventory' }
        $label = $Identity.Split('/')[-1]
        if ($fx.Interrupt -and $label -eq 'area3') { throw (New-Object OperationCanceledException 'Simulated interruption') }
        $fx.Reads += $label
        if ($fx.Denied -and $label -eq 'area4') { throw '403 Access denied' }
        New-SiteFixture $label
    }
    $inventory = Get-SharePointSnapshotTargets Explicit @(1..5 | ForEach-Object { "https://example-tenant.sharepoint.com/sites/area$_" })
    $path = New-SharePointSnapshot Explicit $inventory
    Assert-Throws { Update-SharePointSnapshot $path } 'Simulated interruption'
    $partial = Import-SharePointSnapshot $path
    Assert-Equal $false $partial.Manifest.Complete; Assert-Equal 2 $partial.Manifest.RecordedCount
    Assert-Equal 2 $partial.Records.Count
    $fx.Interrupt=$false; $fx.Denied=$true
    $finished = Update-SharePointSnapshot $path
    Assert-Equal 'area1,area2,area3,area4,area5' ($fx.Reads -join ',')
    Assert-Equal $true $finished.Manifest.Complete; Assert-Equal 5 $finished.Manifest.RecordedCount
    Assert-Equal 1 $finished.Manifest.FailedCount
    foreach ($key in $partial.Records.Keys) { Assert-Equal $partial.Records[$key].ObservedAtUtc $finished.Records[$key].ObservedAtUtc }
    $csv = Export-SharePointSnapshotData $finished
    Assert-Equal 5 @(Import-Csv -LiteralPath $csv | Select-Object -ExpandProperty Url -Unique).Count
    $fx.Denied=$false
    $retry = Update-SharePointSnapshot $path -RetryFailed
    Assert-Equal 0 $retry.Manifest.FailedCount
    Assert-Equal 'area4' $fx.Reads[-1]
    Assert-Equal 6 $fx.Reads.Count
    Assert-Equal 1 @((Get-ChildItem -LiteralPath $retry.RecordsDirectory -Filter '*.json') | Where-Object Name -eq '00000003.json').Count
    Write-Host 'D04 counters: 2 persisted before interruption; resume read only 3 remaining, then 1 failed site retried; 5 unique rows.'
}
Test-Case D05 {
    $fx = @{ Phase=0; Reads=0; Sites=@{} }
    function Get-SPOSite {
        [CmdletBinding()]param($Identity)
        $fx.Reads++
        $label = $Identity.Split('/')[-1]
        if ($fx.Phase -eq 1 -and $label -eq 'denied') { throw 'Access denied' }
        $site = New-SiteFixture $label
        $site | Add-Member NoteProperty SiteId $fx.Sites[$label]
        if ($fx.Phase -eq 0) { $site | Add-Member NoteProperty SharingAllowedDomainList @('B.example.com','A.example.com') }
        else {
            $site.Url = $site.Url.ToUpperInvariant() + '/'
            $site.LockState = 'ReadOnly'
            $site | Add-Member NoteProperty SharingAllowedDomainList 'a.example.com; b.example.com'
        }
        $site
    }
    foreach ($alias in @('one','denied','filtered','new')) { $fx.Sites[$alias] = [guid]::NewGuid().ToString() }
    $base = 'https://example-tenant.sharepoint.com/sites'
    $left = Update-SharePointSnapshot (New-SharePointSnapshot Explicit (Get-SharePointSnapshotTargets Explicit @("$base/one","$base/denied","$base/filtered")))
    $fx.Phase = 1
    $right = Update-SharePointSnapshot (New-SharePointSnapshot Explicit (Get-SharePointSnapshotTargets Explicit @("$base/ONE/","$base/denied","$base/new")))
    $diff = Compare-SharePointSnapshots $left $right
    Assert-Equal 'Unchanged' ($diff.Differences | Where-Object { $_.Setting -eq 'SharingAllowedDomainList' }).Status
    Assert-Equal 'Changed' ($diff.Differences | Where-Object { $_.Setting -eq 'LockState' }).Status
    Assert-Equal 'Unavailable' ($diff.Coverage | Where-Object CurrentUrl -like '*/denied').Status
    Assert-Equal 'NotInCurrentScope' ($diff.Coverage | Where-Object PreviousUrl -like '*/filtered').Status
    Assert-Equal 'NewlyObserved' ($diff.Coverage | Where-Object CurrentUrl -like '*/new').Status
    Assert-Equal 6 $fx.Reads 'Comparisons are local'
    $right.Manifest.TenantKey = 'https://other-admin.sharepoint.com'
    Assert-Throws { Compare-SharePointSnapshots $left $right } 'different tenants'
}
Test-Case D06 {
    $script:SharePointSiteCache = $null
    $script:AuditPath = Join-Path $script:AuditDirectory 'M365-SharePointAdmin-Audit-v2-20260131.csv'
    $site = New-SiteFixture 'pilot' 'Unlock' 'Enabled'
    $site2 = New-SiteFixture 'unknown' 'Unlock' $null
    $target = New-SharePointSiteTarget $site
    $target2 = New-SharePointSiteTarget $site2
    $fx = @{ Reads=0; Sites=@{}; Writes=0; Confirm='yes' }
    $fx.Sites[$site.Url]=$site; $fx.Sites[$site2.Url]=$site2
    function Get-SPOSite { [CmdletBinding()]param($Identity) $fx.Reads++; $fx.Sites[$Identity] }
    function Set-SPOSite {
        [CmdletBinding()]param($Identity,$DenyAddAndCustomizePages)
        $fx.Writes++; throw 'Unexpected custom-script write'
    }
    function Confirm-Action { param($Prompt,$Default) $fx.Confirm -eq 'yes' }
    Write-AuditRecord -Action SetSharePointCustomScriptState -Target $target -RequestedState Allowed -Result Success -Verified $true
    Write-AuditRecord -Action SetSharePointCustomScriptState -Target $target -RequestedState Blocked -Result Success -Verified $true
    Write-AuditRecord -Action SetSharePointCustomScriptState -Target $target2 -RequestedState Allowed -Result PendingPropagation
    $originalTenant = $script:SharePointAdminUrl
    $script:SharePointAdminUrl = 'https://other-admin.sharepoint.com'
    Write-AuditRecord -Action SetSharePointCustomScriptState -Target $target -RequestedState Allowed -Result Success -Verified $true
    $script:SharePointAdminUrl = $originalTenant
    $history = @(Get-SharePointCustomScriptHistory)
    Assert-Equal 2 $history.Count
    Assert-Equal 'Blocked' ($history | Where-Object Url -eq $site.Url).RequestedState
    $report = @(Get-SharePointCustomScriptReview $history)
    Assert-Equal 2 $fx.Reads
    Assert-Equal 'Blocked' ($report | Where-Object Url -eq $site.Url).LiveState
    Assert-Equal 'Unknown' ($report | Where-Object Url -eq $site2.Url).LiveState
    $site.LockState = 'ReadOnly'
    Assert-Throws { Set-SharePointCustomScriptStateSafe $target Allowed } 'Unlock the site'
    $onedrive = New-SiteFixture 'drive'
    $onedrive.Template = 'SPSPERS#10'
    $fx.Sites[$onedrive.Url] = $onedrive
    Assert-Throws { Set-SharePointCustomScriptStateSafe (New-SharePointSiteTarget $onedrive) Allowed } 'OneDrive'
    $root = New-SiteFixture
    $root.Url = 'https://example-tenant.sharepoint.com'
    $fx.Sites[$root.Url] = $root
    Assert-Throws { Set-SharePointCustomScriptStateSafe (New-SharePointSiteTarget $root) Allowed } 'root site'
    $site.LockState = 'Unlock'; $fx.Confirm = 'no'
    Assert-Equal 'Cancelled' (Set-SharePointCustomScriptStateSafe $target Allowed)
    Assert-Equal 0 $fx.Writes
}
function Initialize-SharePointQuickFixture {
    $script:SharePointConnected = $true
    $script:SharePointSiteCache = $null
    $script:SharePointSiteExactIndex = @{}
    $script:SharePointSiteCacheSchemaVersion = 2
    $script:SharePointSiteCacheVariableName = 'ToolkitOfflineSharePointQuick'
}
Test-Case E01 {
    Initialize-SharePointQuickFixture
    $QuickLookup = $true
    $fx = @{ Module=0; Connect=0; Full=0; Exact=0; Known=New-SiteFixture 'known'; New=New-SiteFixture 'new' }
    function Initialize-SharePointModule { $fx.Module++; $true }
    function Connect-SharePointService { $fx.Connect++; $true }
    function Confirm-Action { param($Prompt,$Default) $true }
    function Read-Host { param($Prompt) '0' }
    function Get-SPOSite {
        [CmdletBinding()]param($Identity,$Limit,$IncludePersonalSite)
        if ($Identity) {
            $fx.Exact++
            if ($Identity -eq $fx.New.Url) { $fx.New }
            elseif ($Identity -eq $fx.Known.Url) { $fx.Known }
        }
        else { Assert-Equal 'All' $Limit; $fx.Full++; $fx.Known }
    }
    try {
        Start-M365SharePointAdmin
        Assert-Equal 1 $fx.Module; Assert-Equal 0 $fx.Full
        Assert-Equal $fx.New.Url (Resolve-SharePointSite $fx.New.Url).Identity
        Assert-Equal $null (Resolve-SharePointSite 'https://example-tenant.sharepoint.com/sites/missing')
        Assert-Equal 0 $fx.Full; Assert-Equal 2 $fx.Exact
        Assert-Equal $fx.Known.Url (Resolve-SharePointSite 'know').Identity
        Assert-Equal $fx.Known.Url (Resolve-SharePointSite 'nown').Identity
        Assert-Equal 1 $fx.Full; Assert-Equal 4 $fx.Exact
        Write-Host 'E01 SharePoint counters: zero full reads at startup or exact new-site hit/miss; one load across two fragment searches.'
    }
    finally { Remove-Variable -Scope Global -Name $script:SharePointSiteCacheVariableName -ErrorAction SilentlyContinue }
}
Test-Case E02 {
    Initialize-SharePointQuickFixture
    $fx = @{ Reads=0 }
    function Initialize-SharePointModule { $true }
    function Connect-SharePointService { $true }
    function Confirm-Action { param($Prompt,$Default) $true }
    function Read-Host { param($Prompt) '0' }
    function Get-SPOSite {
        [CmdletBinding()]param($Limit,$IncludePersonalSite)
        Assert-Equal 'All' $Limit; $fx.Reads++; New-SiteFixture
    }
    try {
        Start-M365SharePointAdmin
        Assert-Equal 1 $fx.Reads
        $QuickLookup=$true; $RefreshCache=$true
        $script:SharePointSiteCache=$null
        Start-M365SharePointAdmin
        Assert-Equal 2 $fx.Reads
        $RefreshCache=$false; $Fresh=$true
        $script:SharePointSiteCache=$null
        Start-M365SharePointAdmin
        Assert-Equal 2 $fx.Reads
        Assert-Equal $true (Initialize-SharePointSiteDirectory)
        Assert-Equal 3 $fx.Reads
        Test-StandaloneMissingModuleAndProfile 'SharePoint' 'Microsoft.Online.SharePoint.PowerShell'
        Write-Host 'E02: normal/refresh/fresh mock startup plus three isolated profile/module-decline child launches per service.'
    }
    finally { Remove-Variable -Scope Global -Name $script:SharePointSiteCacheVariableName -ErrorAction SilentlyContinue }
}
Test-Case E03 {
    Initialize-SharePointQuickFixture
    $QuickLookup=$true
    $fx = @{ Full=0; Exact=0; Keys=New-Object System.Collections.Queue; Site=New-SiteFixture }
    function Connect-SharePointService { $true }
    function Read-Host { param($Prompt) if (-not $fx.Keys.Count) { throw "Unexpected prompt: $Prompt" }; $fx.Keys.Dequeue() }
    function Get-SPOSite {
        [CmdletBinding()]param($Identity,$Limit,$IncludePersonalSite)
        if (-not $Identity) { $fx.Full++; throw 'Access denied reading directory' }
        $fx.Exact++
        if ($Identity -like '*/denied') { throw 'Access denied' }
        $fx.Site
    }
    $fx.Keys.Enqueue('no')
    Assert-Equal $null (Resolve-SharePointSite 'fragment')
    Assert-Equal 0 $fx.Full
    $fx.Keys.Enqueue('yes')
    Assert-Throws { Resolve-SharePointSite 'fragment' } 'Access denied'
    Assert-Equal $fx.Site.Url (Resolve-SharePointSite $fx.Site.Url).Identity
    foreach ($key in @('3','6','0','1','https://example-tenant.sharepoint.com/sites/denied','00','0')) { $fx.Keys.Enqueue($key) }
    Invoke-SharePointAdministrationMenu
    Assert-Equal 0 $fx.Keys.Count
    Assert-Equal 1 $fx.Full; Assert-Equal 2 $fx.Exact
}
