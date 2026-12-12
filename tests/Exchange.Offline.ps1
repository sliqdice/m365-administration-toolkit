function Initialize-TraceFixtures {
    $script:MessageTraceResultLimit = 50000
    $script:MessageTraceBulkDetailLimit = 200
    $script:MessageTraceRequestTimes = New-Object System.Collections.ArrayList
    $script:ExchangeRecipientDirectoryCache = $null
    $script:MessageTracePageSize = 2
}
function New-TraceCriteria {
    param($End = $script:clock, [int]$Days = 30)
    return [pscustomobject]@{
        StartUtc = $End.AddDays(-$Days); EndUtc = $End; SenderAddress = ''; RecipientAddress = ''; Subject = ''
        SubjectFilterType = ''; Status = ''; MessageId = ''; MessageTraceId = ''; FromIP = ''; ToIP = ''
        SenderFilterType = ''; LocalTimeZone = 'Local'; SearchType = 'Advanced'
        PeriodLabel = 'Synthetic'; StartLocal = $End.AddDays(-$Days); EndLocal = $End
    }
}
function New-TraceFixture {
    param([string]$Recipient, $Received = $script:clock.AddDays(-7))
    return [pscustomobject]@{
        MessageTraceId = [guid]::NewGuid(); MessageId = '<fixture@example.com>'; SenderAddress = 'sender@example.com'
        RecipientAddress = "$Recipient@example.com"; Status = 'Delivered'; Received = $Received; Subject = 'Synthetic'
    }
}
function New-ExchangeRecipientFixture {
    param([string]$Name, [string]$Type = 'UserMailbox', [string]$Id = ([guid]::NewGuid().ToString()))
    return [pscustomobject]@{
        PrimarySmtpAddress = "$Name@example.com"; DisplayName = $Name; Alias = $Name
        ExternalDirectoryObjectId = $Id; RecipientTypeDetails = $Type; IsDirSynced = $false
    }
}

Test-Case A01 {
    Initialize-TraceFixtures
    $fx = @{ Searches = 0; DetailCalls = @(); Rows = @((New-TraceFixture old), (New-TraceFixture boundary $script:clock.AddDays(-10))) }
    function Get-MessageTraceV2 {
        [CmdletBinding()]param($StartDate,$EndDate,$ResultSize)
        $fx.Searches++
        $fx.Rows | Where-Object { $_.Received -ge $StartDate -and $_.Received -le $EndDate }
    }
    function Get-MessageTraceDetailV2 {
        [CmdletBinding()]param($StartDate,$EndDate,$MessageTraceId,$RecipientAddress)
        $fx.DetailCalls += [pscustomobject]@{ Start = $StartDate; End = $EndDate; Recipient = $RecipientAddress }
        if ($fx.DetailCalls.Count -eq 1) { throw '429 too many requests' }
        [pscustomobject]@{ Event = 'DELIVER'; Date = $script:clock }
    }
    function Read-Host { param($Prompt) '' }
    function Confirm-Action { param($Prompt,$Default) $true }
    $criteria = New-TraceCriteria
    $search = Invoke-MessageTraceSearch $criteria
    Assert-Equal 2 $search.Results.Count 'Boundary result deduplicated'
    Assert-Equal 3 $fx.Searches
    $cache = @{}
    Show-MessageTraceDetail $search.Results[1] $criteria $search $cache
    Assert-Equal $true (Invoke-MessageTraceBulkDetailRetrieval $search.Results $criteria $search $cache)
    Assert-Equal 3 $fx.DetailCalls.Count 'One transient retry and one cached detail'
    foreach ($call in $fx.DetailCalls) {
        Assert-Equal $criteria.EndUtc.AddDays(-10) $call.Start 'Newest containing window selected'
        Assert-Equal 10 ($call.End - $call.Start).TotalDays
        Assert-Equal ([DateTimeKind]::Utc) $call.Start.Kind
    }
    Assert-Equal 6 $script:MessageTraceRequestTimes.Count 'All service attempts budgeted'
    Write-Host "A01 counters: $($fx.Searches) search reads, $($fx.DetailCalls.Count) detail attempts, 2 logical results."
}
Test-Case A02 {
    Initialize-TraceFixtures
    $criteria = New-TraceCriteria -Days 9
    $fixtures = @('one','denied','empty','skipped' | ForEach-Object { New-TraceFixture $_ })
    function Get-MessageTraceV2 { [CmdletBinding()]param($StartDate,$EndDate,$ResultSize) $fixtures }
    function Get-MessageTraceDetailV2 {
        [CmdletBinding()]param($StartDate,$EndDate,$MessageTraceId,$RecipientAddress)
        switch -Wildcard ($RecipientAddress) {
            'one@*' { [pscustomobject]@{ Event = 'DELIVER'; Date = $script:clock } }
            'empty@*' { $null }
            'denied@*' { throw 'Access denied' }
            default { throw 'Unexpected unrelated detail call' }
        }
    }
    $search = Invoke-MessageTraceSearch $criteria
    $search.Complete = $false
    $search.IncompleteReason = 'Synthetic truncation'
    $cache = @{}
    foreach ($row in $fixtures[0..2]) { Get-CachedMessageTraceDetail $row $search $cache | Out-Null }
    $path = Export-MessageTraceDetails $fixtures $criteria $search $cache
    $coverage = @(Import-Csv -LiteralPath ([IO.Path]::ChangeExtension($path,'coverage.csv')))
    Assert-Equal 4 $coverage.Count
    Assert-Equal 1 @(Import-Csv -LiteralPath $path).Count
    Assert-Equal 'Failed,NoEvents,Retrieved,NotRequested' (@($coverage | Sort-Object RecipientAddress | ForEach-Object DetailStatus) -join ',')
    Assert-Equal 'False' $coverage[0].SearchComplete
    Assert-Equal 'Partial' @(Import-Csv -LiteralPath $script:AuditPath)[-1].Result
    $empty = Export-MessageTraceDetails @($fixtures[2]) $criteria $search $cache
    Assert-Equal 0 @(Import-Csv -LiteralPath $empty).Count
    Assert-Equal 'NoEvents' @(Import-Csv -LiteralPath ([IO.Path]::ChangeExtension($empty,'coverage.csv')))[0].DetailStatus
    Write-Host 'A02 counters: four coverage rows, one event; zero-event coverage written.'
}
Test-Case A03 {
    $script:ExchangeRecipientSearchProperties = @('PrimarySmtpAddress')
    $fx = @{ Read = 0; Mailbox = $null }
    function Get-EXORecipient {
        [CmdletBinding()]param($Identity,$Properties)
        $fx.Read++
        if ($Identity -eq 'InternalRef') { New-ExchangeRecipientFixture internal }
    }
    function Get-Mailbox { [CmdletBinding()]param($Identity) $fx.Mailbox }
    function Get-EXOMailboxStatistics { [CmdletBinding()]param($Identity) }
    function Get-MailboxAutoReplyConfiguration { [CmdletBinding()]param($Identity) }
    function Get-MailboxRegionalConfiguration { [CmdletBinding()]param($Identity) }
    $target = ConvertTo-TargetFromExchangeRecipient (New-ExchangeRecipientFixture user)
    foreach ($row in @(
        @('InternalRef','smtp:external@example.com','ForwardingAddress','internal@example.com',$true),
        @('InternalRef','','ForwardingAddress','internal@example.com',$false),
        @('','smtp:external@example.com','ForwardingSmtpAddress','smtp:external@example.com',$false),
        @('','','None','',$false),
        @('OtherRef','smtp:external@example.com','ForwardingAddress','OtherRef',$true))) {
        $fx.Mailbox = [pscustomobject]@{ ForwardingAddress = $row[0]; ForwardingSmtpAddress = $row[1]; DeliverToMailboxAndForward = $row[4] }
        $answer = Get-RecipientInspectorData $target
        Assert-Equal $row[0] $answer.ForwardingAddress; Assert-Equal $row[1] $answer.ForwardingSmtpAddress
        Assert-Equal $row[2] $answer.ForwardingSource; Assert-Equal $row[3] $answer.ForwardingDestination
        Assert-Equal $row[4] $answer.DeliverToMailboxAndForward
    }
    Assert-Equal $false $answer.CollectionComplete
    Assert-Equal 3 $fx.Read
}
Test-Case A04 {
    $empty = (Show-MailFlowDiagnosticSection 'Synthetic' @() 6>&1 | Out-String)
    $unavailable = (Show-MailFlowDiagnosticSection 'Synthetic' @() 'Access denied' 6>&1 | Out-String)
    Assert-Equal $true ($empty -match 'No configuration objects')
    Assert-Equal $true ($unavailable -match 'Unavailable: Access denied')
    $script:ReverseDelegationPartialReasons = New-Object System.Collections.ArrayList
    $target = ConvertTo-TargetFromExchangeRecipient (New-ExchangeRecipientFixture delegate)
    Export-ReverseDelegationAssignments $target @() -IncludeCalendars $true
    $path = (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'ReverseDelegation*').FullName
    $row = Import-Csv -LiteralPath $path
    Assert-Equal 'False' $row.SearchComplete
    Assert-Equal 'True' $row.CalendarsIncluded
    Assert-Equal 'Full Access scan skipped.' $row.PartialReasons
}
Test-Case A05 {
    Initialize-TraceFixtures
    $script:ExchangeRecipientSearchProperties = @('PrimarySmtpAddress')
    $script:NestedGroupTraversalLimit = 500
    $fx = @{ Reads = 0; Authority = 0; Writes = 0; Users = @{}; Members = @(); Cycle = $false }
    $fixture = New-ExchangeRecipientFixture group 'MailUniversalDistributionGroup'
    $fx.Users[$fixture.PrimarySmtpAddress] = $fixture
    $fixture2 = New-ExchangeRecipientFixture nested 'MailUniversalDistributionGroup'
    $fx.Users[$fixture2.PrimarySmtpAddress] = $fixture2
    $csvPath = Join-Path $OutputRoot 'input.csv'
    $inputRows = @(for ($i = 1; $i -le 100; $i++) {
        $principal = New-ExchangeRecipientFixture "user$i"
        $fx.Users[$principal.PrimarySmtpAddress] = $principal
        if ($i -eq 1) { $fx.Members = @($principal) }
        [pscustomobject]@{ TargetGroup = $fixture.PrimarySmtpAddress; MemberIdentity = $principal.PrimarySmtpAddress; Action = 'Add' }
    })
    function Read-BulkCsvPath { param($Purpose) $csvPath }
    function Get-EXORecipient { [CmdletBinding()]param($Identity,$Properties) $fx.Users[$Identity] }
    function Get-DistributionGroup { [CmdletBinding()]param($Identity) $fx.Authority++; $fx.Users[$Identity] }
    function Get-DistributionGroupMember {
        [CmdletBinding()]param($Identity,$ResultSize)
        $fx.Reads++
        if ($Identity -eq $fixture.PrimarySmtpAddress) { $fx.Members }
        elseif ($Identity -eq $fixture2.PrimarySmtpAddress -and $fx.Cycle) { $fixture }
    }
    function Add-DistributionGroupMember {
        [CmdletBinding(SupportsShouldProcess)]param($Identity,$Member,[switch]$BypassSecurityGroupManagerCheck)
        Assert-Equal $fixture.PrimarySmtpAddress $Identity; $fx.Writes++; $fx.Members += $fx.Users[$Member]
    }
    function Confirm-Action { param($Prompt,$Default) $true }
    $inputRows | Export-Csv -LiteralPath $csvPath -NoTypeInformation
    $BulkPreviewOnly = $true
    # Send streams to local output suppression; otherwise this 100-row preview is noisy.
    Invoke-BulkExchangeGroupMemberImport 6>$null
    Assert-Equal 1 $fx.Reads; Assert-Equal 1 $fx.Authority; Assert-Equal 0 $fx.Writes
    $preflight = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter '*Preflight*').FullName)
    Assert-Equal 99 @($preflight | Where-Object PlannedChange -eq 'Add').Count
    Assert-Equal 1 @($preflight | Where-Object PlannedChange -eq 'NoChange').Count
    Write-Host 'A05 counters: 100 rows, 1 authority read, 1 membership read, 99 adds planned, 1 no-change.'
    $distinct = [pscustomobject]@{ Identity = 'user1@example.com'; ObjectId = [guid]::NewGuid().ToString() }
    Assert-Equal $false (Test-BulkMemberPresent (Get-BulkGroupMemberSnapshot ([pscustomobject]@{ Identity=$fixture.PrimarySmtpAddress; ObjectId=$fixture.ExternalDirectoryObjectId }) @{}) $distinct)
    # Verify apply reads are separate, a duplicate blocks the whole batch, and a live existing edge blocks a cycle.
    $BulkPreviewOnly = $false
    $fx.Reads = 0
    $inputRows[1] | Export-Csv -LiteralPath $csvPath -NoTypeInformation
    Invoke-BulkExchangeGroupMemberImport 6>$null
    Assert-Equal 1 $fx.Writes; Assert-Equal 3 $fx.Reads
    @($inputRows[2],$inputRows[2]) | Export-Csv -LiteralPath $csvPath -NoTypeInformation
    Invoke-BulkExchangeGroupMemberImport 6>$null
    Assert-Equal 1 $fx.Writes
    $fx.Cycle = $true
    [pscustomobject]@{ TargetGroup = $fixture.PrimarySmtpAddress; MemberIdentity = $fixture2.PrimarySmtpAddress; Action = 'Add' } |
        Export-Csv -LiteralPath $csvPath -NoTypeInformation
    Invoke-BulkExchangeGroupMemberImport 6>$null
    Assert-Equal 1 $fx.Writes
}
Test-Case B01 {
    $script:NestedGroupTraversalLimit = 5000
    $root = New-ExchangeRecipientFixture staff 'MailUniversalDistributionGroup'
    $nested = New-ExchangeRecipientFixture operations 'MailUniversalSecurityGroup'
    $other = New-ExchangeRecipientFixture other 'MailUniversalDistributionGroup'
    $user = New-ExchangeRecipientFixture user
    $projection = $user.PSObject.Copy()
    $projection.ExternalDirectoryObjectId = ''
    $hybrid = New-ExchangeRecipientFixture hybrid 'RemoteUserMailbox'
    $hybrid | Add-Member NoteProperty ExternalEmailAddress 'smtp:hybrid@routing.example.com'
    $fx = @{ Reads = 0; Tree = @{
        'staff@example.com' = @($user,$projection,$nested,$other)
        'operations@example.com' = @($root,$user,$hybrid)
        'other@example.com' = @($nested)
    } }
    function Get-DistributionGroupMember { [CmdletBinding()]param($Identity,$ResultSize) $fx.Reads++; $fx.Tree[$Identity] }
    $answer = Get-ExchangeEffectiveGroupMembers -RootGroup $root -SelectedRecipient $user -SelectedSmtp $user.PrimarySmtpAddress
    Assert-Equal 3 $fx.Reads
    Assert-Equal 2 $answer.Stats.UniqueRecipients
    Assert-Equal 3 $answer.SelectedPaths.Count
    Assert-Equal 3 ($answer.Members | Where-Object PrimarySmtpAddress -eq 'user@example.com').PathCount
    Assert-Equal 2 $answer.Stats.CyclesSkipped
    Assert-Equal $false ($answer.Members | Where-Object PrimarySmtpAddress -eq 'hybrid@example.com').IsExternal
    $paths = Export-ExchangeEffectiveGroupMembers $answer
    Assert-Equal 2 @(Import-Csv -LiteralPath $paths.MembersPath).Count
    Assert-Equal $false (Test-Path -LiteralPath $script:AuditPath)
    $fx.Tree['staff@example.com'] = @($user,$nested)
    $answer = Get-ExchangeEffectiveGroupMembers -RootGroup $root -SelectedRecipient $user
    Assert-Equal 2 $answer.SelectedPaths.Count
    $fx.Reads = 0
    $script:NestedGroupTraversalLimit = 3
    $partial = Get-ExchangeEffectiveGroupMembers -RootGroup $root -SelectedRecipient $user
    Assert-Equal $true $partial.Stats.Truncated
    Assert-Equal 1 $fx.Reads 'No extra membership read past the budget'
    Assert-Equal 'Found; other paths unknown' (Get-ExchangeGroupMembershipSection $partial 'Fixture').Items[0].Finding
    $fx.Tree['staff@example.com'] = @($nested,$other)
    $partial = Get-ExchangeEffectiveGroupMembers -RootGroup $root -SelectedRecipient $user
    Assert-Equal 'Unknown' (Get-ExchangeGroupMembershipSection $partial 'Fixture').Items[0].Finding
    $contact = New-ExchangeRecipientFixture contact MailContact
    $contact | Add-Member NoteProperty ExternalEmailAddress 'smtp:external@example.net'
    $fx.Tree['staff@example.com'] = @($contact)
    $external = Get-ExchangeEffectiveGroupMembers -RootGroup $root -SelectedSmtp 'external@example.net'
    Assert-Equal 1 $external.SelectedPaths.Count 'External delivery address matches a contact projection'
    Write-Host 'B01 counters: direct plus nested paths, shared branch visited twice with one live read; duplicate endpoint projection collapsed.'
}
Test-Case B02 {
    $script:NestedGroupTraversalLimit = 5000
    $root = New-ExchangeRecipientFixture staff MailUniversalDistributionGroup
    $ddg = New-ExchangeRecipientFixture dynamic DynamicDistributionGroup
    $unified = New-ExchangeRecipientFixture unified GroupMailbox
    $user = New-ExchangeRecipientFixture user
    $fx = @{ Static = 0; Stored = 0; Preview = 0; Links = @(); StoredPresent = $true; PreviewPresent = $false; Denied = $false }
    function Get-DistributionGroupMember { [CmdletBinding()]param($Identity,$ResultSize) Assert-Equal 'staff@example.com' $Identity; $fx.Static++; $ddg; $unified }
    function Get-DynamicDistributionGroup { [CmdletBinding()]param($Identity) [pscustomobject]@{ RecipientFilter = 'Synthetic'; RecipientContainer = 'ScopeFixture' } }
    function Get-DynamicDistributionGroupMember {
        [CmdletBinding()]param($Identity,$ResultSize)
        $fx.Stored++
        if ($fx.Denied) { throw 'Access denied' }
        if ($fx.StoredPresent) { $user }
    }
    function Get-Recipient {
        [CmdletBinding()]param($RecipientPreviewFilter,$ResultSize,$OrganizationalUnit)
        Assert-Equal 'ScopeFixture' $OrganizationalUnit
        $fx.Preview++
        if ($fx.PreviewPresent) { $user }
    }
    function Get-UnifiedGroupLinks {
        [CmdletBinding()]param($Identity,$LinkType,$ResultSize)
        $fx.Links += $LinkType
        if ($LinkType -eq 'Members') { $user }
    }
    foreach ($fixture in @(@($true,$false,$false,'Yes','No'),@($false,$true,$false,'No','Yes'),@($true,$true,$false,'Yes','Yes'),@($false,$true,$true,'Unknown','Yes'))) {
        $fx.StoredPresent=$fixture[0]; $fx.PreviewPresent=$fixture[1]; $fx.Denied=$fixture[2]; $cache=@{}
        $stored = Get-ExchangeEffectiveGroupMembers -RootGroup $root -DynamicSource Stored -SelectedRecipient $user -ReadCache $cache -SkipUnifiedMemberCounts
        $preview = Get-ExchangeEffectiveGroupMembers -RootGroup $root -DynamicSource Preview -SelectedRecipient $user -ReadCache $cache -SkipUnifiedMemberCounts
        $a = Get-ExchangeGroupMembershipSection $stored 'Stored'
        $b = Get-ExchangeGroupMembershipSection $preview 'Preview'
        Assert-Equal $fixture[3] $a.Items[-1].Recipient
        Assert-Equal $fixture[4] $b.Items[-1].Recipient
        Assert-Equal 1 $stored.UnifiedTargets.Count
        Assert-Equal 1 @($stored.Members | Where-Object Delivery -eq 'GroupMailbox').Count
    }
    Assert-Equal 4 $fx.Static; Assert-Equal 4 $fx.Stored; Assert-Equal 4 $fx.Preview; Assert-Equal 0 $fx.Links.Count
    $links = @(Get-ExchangeUnifiedRecipientLinks $unified $user 'user@example.com')
    Assert-Equal 'Members,Subscribers' ($fx.Links -join ',')
    Assert-Equal $true $links[0].Items[0].Present; Assert-Equal $false $links[1].Items[0].Present
    Write-Host 'B02 counters: four DDG source combinations, one shared static read per run, two separate link reads.'
}
Test-Case B03 {
    Initialize-TraceFixtures
    $a = New-TraceFixture target $script:clock.AddDays(-8)
    $b = New-TraceFixture target $script:clock.AddDays(-7)
    $c = New-TraceFixture target $script:clock.AddDays(-6)
    $x = New-TraceFixture other $script:clock.AddDays(-5)
    $g = New-TraceFixture group $script:clock.AddDays(-7)
    $criteria = New-TraceCriteria -Days 9
    function Get-MessageTraceV2 {
        [CmdletBinding()]param($StartDate,$EndDate,$ResultSize,$RecipientAddress,$MessageId)
        if (-not $fx.Pivot) { $a;$b;$c;$x; return }
        Assert-Equal '<fixture@example.com>' $MessageId
        if ($RecipientAddress -eq 'group@example.com') { $g }
        elseif ($RecipientAddress -eq 'target@example.com') { $b; $x }
        else { throw 'Unexpected unrelated trace query' }
    }
    $fx = @{ Details = @(); Keys = New-Object System.Collections.Queue; Pivot = $false }
    function Get-MessageTraceDetailV2 {
        [CmdletBinding()]param($StartDate,$EndDate,$MessageTraceId,$RecipientAddress)
        $fx.Details += "$MessageTraceId"
        if ($fx.Pivot) {
            Assert-Equal 'group@example.com' $RecipientAddress
            [pscustomobject]@{ Event = 'EXPAND'; Date = $script:clock }
        }
        else {
            Assert-Equal 'target@example.com' $RecipientAddress
            [pscustomobject]@{ Event = 'DELIVER'; Date = $script:clock }
        }
    }
    function Read-Host { param($Prompt) if (-not $fx.Keys.Count) { throw "Unexpected input: $Prompt" }; $fx.Keys.Dequeue() }
    $search = Invoke-MessageTraceSearch $criteria
    Assert-Equal 'Skipped' (Get-ExchangeSelectedTraceSections -Recipient 'target@example.com').Status
    $search.Complete = $false; $search.IncompleteReason = 'Truncated test'
    $unmatched = Get-ExchangeSelectedTraceSections -SearchResult $search -Selection @($x) -Recipient 'target@example.com' -CollectDetails
    Assert-Equal 'Partial' $unmatched.Status; Assert-Equal 0 $unmatched.Items.Count
    Assert-Equal $true ($unmatched.Reason -match 'Delivery unconfirmed')
    Assert-Equal 0 $fx.Details.Count
    # Same Internet Message-ID, distinct trace IDs. There is no implicit choice.
    $fx.Keys.Enqueue('0')
    Assert-Equal $null (Read-ExchangeTraceCaseRow @($a,$b) 'Ambiguous synthetic ID')
    foreach ($key in @('F','target@example.com','Delivered','P','3','2','','C','0')) { $fx.Keys.Enqueue($key) }
    Assert-Equal 'Back' (Invoke-MessageTraceResultsMenu $search $criteria)
    Assert-Equal 1 $fx.Details.Count; Assert-Equal "$($b.MessageTraceId)" $fx.Details[0]
    $case = Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'Exchange-DeliveryCase*').FullName
    Assert-Equal "$($b.MessageTraceId)" $case.MessageTraceId
    Assert-Equal 'DELIVER' $case.LastEvent; Assert-Equal 'Partial' $case.SectionStatus
    function Read-MessageTracePeriod { $criteria }
    function Confirm-Action { param($Prompt,$Default) $true }
    $fx.Pivot = $true
    $fx.Keys.Enqueue('<fixture@example.com>'); $fx.Keys.Enqueue('1')
    $pivot = @(Invoke-ExchangeGroupTracePivot 'group@example.com' 'target@example.com')
    Assert-Equal 2 $pivot.Count
    Assert-Equal 'EXPAND' $pivot[0].Items[0].LastEvent
    Assert-Equal $true ($pivot[0].Items[0].Finding -match 'Delivery unconfirmed')
    Assert-Equal 0 $pivot[1].Items.Count 'Same Internet Message-ID on a different trace does not establish delivery'
    Assert-Equal 2 $fx.Details.Count 'Only one additional, explicitly selected detail was read'
}
Test-Case B04 {
    $fx = @{ Mode = 'Allowed'; Reads = 0 }
    function Get-InboxRule {
        [CmdletBinding()]param($Mailbox,[switch]$IncludeHidden)
        Assert-Equal 'user@example.com' $Mailbox
        $fx.Reads++
        if ($fx.Mode -eq 'Denied' -and $IncludeHidden) { throw 'Access denied reading hidden rules' }
        if ($fx.Mode -eq 'Empty') { $null; return }
        [pscustomobject]@{ Name = 'Editable, quoted "fixture"'; Enabled = $true; Priority = 2; MarkAsRead = $false; Description = 'RULE BODY MUST NOT EXPORT' }
        [pscustomobject]@{ Name = 'Disabled'; Enabled = $false; Priority = 0 }
        [pscustomobject]@{ Name = 'First'; Enabled = $true; Priority = 1; DeleteMessage = $true }
    }
    $skipped = Get-ExchangeInboxRuleSection -Mailbox 'user@example.com'
    Assert-Equal 'Skipped' $skipped.Status; Assert-Equal 0 $fx.Reads
    $allowed = Get-ExchangeInboxRuleSection -Mailbox 'user@example.com' -IncludeRules
    Assert-Equal 'Complete' $allowed.Status; Assert-Equal '1,2' ($allowed.Items.Priority -join ',')
    Assert-Equal $false $allowed.Items[1].MarkAsRead
    $fx.Mode = 'Denied'
    $denied = Get-ExchangeInboxRuleSection -Mailbox 'user@example.com' -IncludeRules
    Assert-Equal 'Partial' $denied.Status; Assert-Equal 3 $fx.Reads
    $fx.Mode = 'Empty'
    $empty = Get-ExchangeInboxRuleSection -Mailbox 'user@example.com' -IncludeRules
    Assert-Equal 'Complete' $empty.Status; Assert-Equal 0 $empty.Items.Count
    function Get-InboxRule { [CmdletBinding()]param($Mailbox) Assert-Equal 'user@example.com' $Mailbox; $fx.Reads++ }
    $unsupported = Get-ExchangeInboxRuleSection -Mailbox 'user@example.com' -IncludeRules
    Assert-Equal 'Partial' $unsupported.Status; Assert-Equal $true ($unsupported.Reason -match 'unsupported')
    $path = Export-ExchangeInvestigation DeliveryCase 'user@example.com' @($allowed,$empty,$unsupported)
    Assert-Equal 5 $fx.Reads 'Export does not query'
    $rows = @(Import-Csv -LiteralPath $path)
    Assert-Equal 4 $rows.Count; Assert-Equal 1 @($rows.RunId | Select-Object -Unique).Count
    Assert-Equal $false ((Get-Content -LiteralPath $path -Raw) -match 'RULE BODY MUST NOT EXPORT')
}
Test-Case B05 {
    Initialize-TraceFixtures
    $script:ExchangeRecipientSearchProperties = @('DisplayName')
    $a = New-ExchangeRecipientFixture room 'RoomMailbox'
    $b = New-ExchangeRecipientFixture cart 'EquipmentMailbox'
    $fx = @{ Book = 0; Calendars = 0; Folder = @(); Keys = New-Object System.Collections.Queue }
    function Get-EXORecipient { [CmdletBinding()]param($Identity,$Properties) if ($Identity -eq 'room@example.com') { $a } else { $b } }
    function Read-Host { param($Prompt) $fx.Keys.Dequeue() }
    function Confirm-Action { param($Prompt,$Default) $true }
    function Get-CalendarProcessing {
        [CmdletBinding()]param($Identity)
        $fx.Book++
        [pscustomobject]@{ AutomateProcessing = 'AutoAccept'; BookingWindowInDays = if ($Identity -eq 'room@example.com') { 90 } else { 30 }; AllowConflicts = $false }
    }
    function Get-EXOMailboxFolderStatistics {
        [CmdletBinding()]param($Identity,$FolderScope)
        $fx.Calendars++
        [pscustomobject]@{ FolderType = 'Calendar'; FolderPath = '/Kalender' }
    }
    function Get-MailboxFolderPermission {
        [CmdletBinding()]param($Identity,$ResultSize)
        $fx.Folder += $Identity
        if ($Identity -like 'cart@*') { throw 'Access denied' }
        [pscustomobject]@{ User = 'Default'; AccessRights = @('AvailabilityOnly') }
    }
    $room = ConvertTo-TargetFromExchangeRecipient $a -ReadOnly
    $cart = ConvertTo-TargetFromExchangeRecipient $b -ReadOnly
    Assert-Equal $false $room.Supported; Assert-Equal $false $cart.Supported
    $left = Get-ExchangeResourceSnapshot $room
    $right = Get-ExchangeResourceSnapshot $cart
    Assert-Equal 'Complete' $left.Sections[1].Status; Assert-Equal 'Partial' $right.Sections[1].Status
    Assert-Equal 'room@example.com:\Kalender' $fx.Folder[0]
    $diff = @(Compare-ExchangeResourceSnapshots $left $right)
    Assert-Equal 'Different' ($diff | Where-Object Field -eq BookingWindowInDays).Comparison
    Assert-Equal 'Unknown' ($diff | Where-Object Field -eq Default).Comparison
    foreach ($key in @('room@example.com','cart@example.com')) { $fx.Keys.Enqueue($key) }
    Invoke-ExchangeResourceInspector
    Assert-Equal 4 $fx.Book; Assert-Equal 4 $fx.Calendars
    $rows = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'Exchange-ResourceInventory*').FullName)
    Assert-Equal 1 @($rows.Scope | Select-Object -Unique).Count
    Assert-Equal 'room@example.com; cart@example.com' $rows[0].Scope
}
Test-Case D01 {
    Initialize-TraceFixtures
    $script:ExchangeRecipientSearchProperties = @('PrimarySmtpAddress')
    $script:PrincipalResolutionCache = @{}
    $script:PermissionVerificationTimeoutSeconds = 5
    $script:NestedGroupTraversalLimit = 500
    $fx = @{ Members=@(); Owners=@('old@example.com'); FullAccess=$false; WriteOrder=@(); RejectWrites=$false; Confirm=$false; Recipients=@{} }
    foreach ($fixture in @((New-ExchangeRecipientFixture staff MailUniversalDistributionGroup), (New-ExchangeRecipientFixture shared SharedMailbox),
        (New-ExchangeRecipientFixture old), (New-ExchangeRecipientFixture alice), (New-ExchangeRecipientFixture bob))) {
        $fx.Recipients[$fixture.PrimarySmtpAddress] = $fixture
    }
    $fx.Recipients['staff@example.com'] | Add-Member NoteProperty ManagedBy @()
    $input = Join-Path $OutputRoot 'input.csv'
    $fx.Input = $input
    function Read-BulkCsvPath { param($Purpose) $fx.Input }
    function Confirm-Action { param($Prompt,$Default) $fx.Confirm }
    function Get-EXORecipient { [CmdletBinding()]param($Identity,$Properties) $fx.Recipients[$Identity] }
    function Get-DistributionGroup {
        [CmdletBinding()]param($Identity)
        Assert-Equal 'staff@example.com' $Identity
        $fx.Recipients[$Identity].ManagedBy = $fx.Owners
        $fx.Recipients[$Identity]
    }
    function Get-DistributionGroupMember { [CmdletBinding()]param($Identity,$ResultSize) $fx.Members }
    function Add-DistributionGroupMember {
        [CmdletBinding(SupportsShouldProcess)]param($Identity,$Member,[switch]$BypassSecurityGroupManagerCheck)
        if ($fx.RejectWrites) { throw 'Unexpected write' }
        $fx.WriteOrder += 'Add Member'; $fx.Members += $fx.Recipients[$Member]
    }
    function Set-DistributionGroup {
        [CmdletBinding(SupportsShouldProcess)]param($Identity,$ManagedBy,[switch]$BypassSecurityGroupManagerCheck)
        if ($fx.RejectWrites) { throw 'Unexpected write' }
        if ($ManagedBy['Add']) { $fx.Owners += $ManagedBy['Add']; $fx.WriteOrder += 'Add Owner' }
        if ($ManagedBy['Remove']) { $fx.Owners = @($fx.Owners | Where-Object { $_ -ine $ManagedBy['Remove'] }); $fx.WriteOrder += 'Remove Owner' }
    }
    function Get-EXOMailboxPermission {
        [CmdletBinding()]param($Identity,$User,$ResultSize)
        if ($fx.FullAccess) { [pscustomobject]@{ User=$User; IsInherited=$false; Deny=$false; AccessRights=@('FullAccess') } }
    }
    function Get-EXORecipientPermission { [CmdletBinding()]param($Identity,$Trustee,$AccessRights,$ResultSize) }
    function Get-Mailbox { [CmdletBinding()]param($Identity) [pscustomobject]@{ GrantSendOnBehalfTo=@('alice@example.com') } }
    function Add-MailboxPermission {
        [CmdletBinding(SupportsShouldProcess)]param($Identity,$User,$AccessRights,$InheritanceType,$AutoMapping)
        if ($fx.RejectWrites) { throw 'Unexpected write' }
        $fx.WriteOrder += 'FullAccess'; $fx.FullAccess=$true
        Assert-Equal $false $AutoMapping
    }
    function Add-RecipientPermission {
        [CmdletBinding(SupportsShouldProcess)]param($Identity,$Trustee,$AccessRights)
        if ($fx.RejectWrites) { throw 'Unexpected write' }
        $fx.WriteOrder += 'SendAs'; throw '403 denied'
    }
    $imports = @(
        @{ Command = 'Invoke-BulkExchangeGroupMemberImport'; Rows = @([pscustomobject]@{ TargetGroup='staff@example.com'; MemberIdentity='alice@example.com'; Action='Add' }) }
        @{ Command = 'Invoke-BulkExchangeGroupOwnerImport'; Rows = @(
            [pscustomobject]@{ TargetGroup='staff@example.com'; OwnerIdentity='old@example.com'; Action='Remove' },
            [pscustomobject]@{ TargetGroup='staff@example.com'; OwnerIdentity='bob@example.com'; Action='Add' }) }
        @{ Command = 'Invoke-BulkExchangeMailboxDelegateImport'; Rows = @([pscustomobject]@{ TargetMailbox='shared@example.com'; UserIdentity='alice@example.com';
            Action='Add'; FullAccess='True'; SendAs='True'; SendOnBehalf='True'; AutoMapping='False' }) }
    )
    foreach ($import in $imports) {
        $import.Rows | Export-Csv -LiteralPath $fx.Input -NoTypeInformation
        $writesBefore = $fx.WriteOrder.Count
        $fx.RejectWrites=$true; $BulkPreviewOnly=$true
        & $import.Command 6>$null
        $BulkPreviewOnly=$false; $fx.Confirm=$false
        & $import.Command 6>$null
        Assert-Equal $writesBefore $fx.WriteOrder.Count
        $fx.RejectWrites=$false; $fx.Confirm=$true
        & $import.Command 6>$null
    }
    Assert-Equal 'Add Member,Add Owner,Remove Owner,FullAccess,SendAs' ($fx.WriteOrder -join ',')
    $paths = @(Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'Batch-Steps-v1*')
    Assert-Equal 3 $paths.Count
    $all = @(foreach ($path in $paths) {
        $ledger = @(Import-ToolkitBatchLedger $path.FullName)
        $readback = @(Import-Csv -LiteralPath (Invoke-ToolkitBatchRecheck $path.FullName -IncludeVerified))
        Assert-Equal $ledger.Count $readback.Count
        Assert-Equal $true (@($readback | Where-Object RecheckStatus -notin @('NowMatches','StillDifferent')).Count -eq 0)
        $ledger
    })
    Assert-Equal 5 $fx.WriteOrder.Count 'Recheck made no writes'
    Assert-Equal 6 $all.Count
    $owner = @($all | Where-Object Operation -eq 'ExchangeGroupOwners')
    Assert-Equal '3,2' ($owner.RowNumber -join ',')
    $delegate = @($all | Where-Object Operation -eq 'ExchangeMailboxDelegates')
    Assert-Equal 'Success,Failed,NoChange' ($delegate.Result -join ',')
    Assert-Equal 'True,False,' ($delegate.WriteAccepted -join ',')
    $summary = Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'ExchangeMailboxDelegates-Results*').FullName
    Assert-Equal 'Partial' $summary.Result
    Assert-BatchAuditRoundTrip $all
    Write-Host 'D01 Exchange counters: 3 import types, 6 ledger steps, 5 mocked apply writes, 0 preview/cancellation/recheck writes.'
}
function Initialize-ExchangeQuickFixture {
    Initialize-TraceFixtures
    $script:ExchangeRecipientSearchProperties = @('DisplayName','Alias','PrimarySmtpAddress','RecipientTypeDetails','ExternalDirectoryObjectId')
    $script:ExchangeRecipientCacheSchemaVersion = 2
    $script:ExchangeRecipientCacheVariableName = 'ToolkitOfflineExchangeQuick'
    $script:ExchangeRecipientDirectoryLoadedAtUtc = $null
    $script:ExchangeRecipientExactIndex = @{}
    $script:PrincipalResolutionCache = @{}
    $script:MaximumDisplayedSearchCandidates = 20
}
Test-Case E01 {
    Initialize-ExchangeQuickFixture
    $QuickLookup = $true
    $fx = @{ Module=0; Connect=0; Full=0; Exact=0; Fixture=New-ExchangeRecipientFixture pilot }
    function Initialize-ExchangeModule { $fx.Module++; $true }
    function Connect-ExchangeService { $fx.Connect++; $script:Administrator='operator@example.com'; $script:ConnectionContext='Exchange synthetic' }
    function Confirm-Action { param($Prompt,$Default) $true }
    function Get-EXORecipient {
        [CmdletBinding()]param($Identity,$ResultSize,$Properties)
        if ($Identity) {
            $fx.Exact++
            if ($Identity -in @($fx.Fixture.PrimarySmtpAddress,$fx.Fixture.ExternalDirectoryObjectId)) { $fx.Fixture }
        }
        else { Assert-Equal 'Unlimited' $ResultSize; $fx.Full++; $fx.Fixture }
    }
    function Read-Host { param($Prompt) '0' }
    Start-M365ExchangeAdmin
    Assert-Equal 1 $fx.Module; Assert-Equal 1 $fx.Connect; Assert-Equal 0 $fx.Full
    Assert-Equal 'pilot' (Resolve-ExchangeRecipientSearch 'pilot@example.com').Alias
    Assert-Equal 'pilot' (Resolve-ExchangeRecipientSearch $fx.Fixture.ExternalDirectoryObjectId).Alias
    Assert-Equal $null (Resolve-ExchangeRecipientSearch 'missing@example.com')
    Assert-Equal 'LiteralSmtpAddress' (Resolve-MessageTraceAddressInput 'external@example.net').Type
    Assert-Equal 3 $fx.Exact; Assert-Equal 0 $fx.Full
    Assert-Equal 'pilot' (Resolve-ExchangeRecipientSearch 'pil').Alias
    Assert-Equal 'pilot' (Resolve-ExchangeRecipientSearch 'ilo').Alias
    Assert-Equal 1 $fx.Full
    Remove-Variable -Scope Global -Name $script:ExchangeRecipientCacheVariableName
    Write-Host 'E01 Exchange counters: zero full reads at startup/exact hit/miss and literal trace input; one load for two partial searches.'
}
Test-Case E02 {
    Initialize-ExchangeQuickFixture
    $fx = @{ Full=0; Fixture=New-ExchangeRecipientFixture pilot }
    function Initialize-ExchangeModule { $true }
    function Connect-ExchangeService { $script:Administrator='operator@example.com' }
    function Get-EXORecipient {
        [CmdletBinding()]param($ResultSize,$Properties)
        Assert-Equal 'Unlimited' $ResultSize; $fx.Full++; $fx.Fixture
    }
    function Read-Host { param($Prompt) '0' }
    try {
        Start-M365ExchangeAdmin
        Assert-Equal 1 $fx.Full
        $QuickLookup=$true; $RefreshCache=$true
        $script:ExchangeRecipientDirectoryCache=$null
        Start-M365ExchangeAdmin
        Assert-Equal 2 $fx.Full
        $RefreshCache=$false; $Fresh=$true
        $script:ExchangeRecipientDirectoryCache=$null
        Start-M365ExchangeAdmin
        Assert-Equal 2 $fx.Full
        function Confirm-Action { param($Prompt,$Default) $true }
        Assert-Equal 'pilot' (Resolve-ExchangeRecipientSearch 'pil').Alias
        Assert-Equal 3 $fx.Full
        Test-StandaloneMissingModuleAndProfile 'Exchange' 'ExchangeOnlineManagement'
    }
    finally { Remove-Variable -Scope Global -Name $script:ExchangeRecipientCacheVariableName -ErrorAction SilentlyContinue }
}
Test-Case E03 {
    Initialize-ExchangeQuickFixture
    $QuickLookup=$true
    $fx = @{ Keys=New-Object System.Collections.Queue; Full=0; Exact=0; Deny=$false }
    $fixture = New-ExchangeRecipientFixture user
    function Get-EXORecipient {
        [CmdletBinding()]param($Identity,$Properties,$ResultSize)
        if (-not $Identity) { $fx.Full++; throw 'Access denied loading directory' }
        $fx.Exact++
        if ($fx.Deny) { throw 'Access denied' }
        $fixture
    }
    function Read-Host { param($Prompt) if (-not $fx.Keys.Count) { throw "Unexpected prompt: $Prompt" }; $fx.Keys.Dequeue() }
    $fx.Keys.Enqueue('0')
    Assert-Throws { Resolve-ExchangeRecipientSearch 'partial' } 'cancelled'
    Assert-Equal 0 $fx.Full
    $fx.Keys.Enqueue('yes')
    Assert-Throws { Resolve-ExchangeRecipientSearch 'partial' } 'Access denied'
    Assert-Equal 'user' (Resolve-ExchangeRecipientSearch 'user@example.com').Alias
    foreach ($key in @('8','00','9','0','8','forbidden@example.com','0')) { $fx.Keys.Enqueue($key) }
    $fx.Deny = $true
    Invoke-ExchangeAdministrationMenu
    Assert-Equal 0 $fx.Keys.Count
    Assert-Equal 1 $fx.Full
    Assert-Equal 2 $fx.Exact
    Assert-Equal 'Unavailable' (Get-ExchangeInboxRuleSection -Mailbox 'user@example.com' -IncludeRules).Status
}
Test-Case E04 {
    $file = Join-Path $repository 'M365-Exchange-Admin.ps1'
    $data = [IO.File]::ReadAllBytes($file)
    Assert-Equal '239,187,191' ($data[0..2] -join ',')
    $quote = 'Caf' + [char]0xE9 + ', "sample"'
    $key = '123456789012345678901234567890'
    $path = Get-UniqueMessageTraceExportPath 'roundtrip'
    $columns = @('Text','Id','Phone','Flag','Unknown')
    Export-ToolkitEvidenceCsv -LiteralPath $path -Columns $columns -Rows @([pscustomobject]@{
        Text=$quote; Id=$key; Phone='+12025550101;ext=0005'; Flag=$false; Unknown=$null
    })
    $row = Import-Csv -LiteralPath $path -Encoding UTF8
    Assert-Equal $quote $row.Text; Assert-Equal $key $row.Id
    Assert-Equal '+12025550101;ext=0005' $row.Phone; Assert-Equal 'False' $row.Flag; Assert-Equal '' $row.Unknown
    $empty = Get-UniqueMessageTraceExportPath 'roundtrip'
    Export-ToolkitEvidenceCsv -LiteralPath $empty -Columns $columns
    Assert-Equal 1 @(Get-Content -LiteralPath $empty).Count
    Assert-Equal 0 @(Import-Csv -LiteralPath $empty).Count
    Assert-Equal $true ($path -ne $empty)
    $date = [datetime]::SpecifyKind($script:clock,[DateTimeKind]::Utc)
    Assert-Equal $date (ConvertTo-MessageTraceUtc (ConvertFrom-MessageTraceUtc $date))
    Assert-Equal $true ((Format-MessageTraceLocalTime $date) -match '[+-]\d\d:\d\d$')
    $target = ConvertTo-TargetFromExchangeRecipient (New-ExchangeRecipientFixture user)
    Write-AuditRecord 'Fixture' $target -Result 'Success' -Verified $true -Details $quote
    Write-AuditRecord 'Fixture' $target -Result 'Failed' -ErrorMessage 'Authorization=Bearer fake-token; access_token=bogus'
    $audit = @(Import-Csv -LiteralPath $script:AuditPath)
    Assert-Equal 2 $audit.Count
    Assert-Equal $quote $audit[0].Details
    Assert-Equal $false ($audit[1].ErrorMessage -match 'fake-token|bogus')
    Assert-Equal 'TimestampLocal' $audit[0].PSObject.Properties.Name[0]
}
