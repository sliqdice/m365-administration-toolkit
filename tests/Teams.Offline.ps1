function New-TeamsUserFixture {
    param([string]$Alias, $Policy = 'Tag:Existing')
    return [pscustomobject]@{
        UserPrincipalName = "$Alias@example.com"; DisplayName = $Alias; Identity = [guid]::NewGuid().ToString()
        TeamsMeetingPolicy = $Policy; TenantDialPlan = 'Tag:Dial'; OnlineVoiceRoutingPolicy = 'Tag:Route'
        TeamsSurvivableBranchAppliancePolicy = 'Tag:Sba'; OnPremLineUri = $null; LineUri = $null
    }
}
Test-Case A07 {
    $user = New-TeamsUserFixture first
    $user.Identity = '11111111-1111-1111-1111-111111111111'
    $otherId = '22222222-2222-2222-2222-222222222222'
    $target = New-TeamsTargetFromOnlineUser $user $user.UserPrincipalName
    $phone = '+12025550123;ext=004'
    $fx = @{ Assignments = @(); Writes = 0; NumberReads = 0; TargetReads = 0; NumberReadsAtWrite = 0; BoundCategories = 0; WriteIdentity = ''
        ReadBackCategory = 'Alternate'; ReadBackTarget = $target.ObjectId; AmbiguousError = $false; ReassignedUser = $false }
    function Get-CsOnlineUser {
        [CmdletBinding()]param($Identity)
        if ($fx.ReassignedUser) {
            [pscustomobject]@{ UserPrincipalName=$user.UserPrincipalName; Identity=$otherId }
        }
        elseif ($Identity -eq $user.UserPrincipalName) { $user }
        else { New-TeamsUserFixture ($Identity -split '@')[0] }
    }
    function Get-CsPhoneNumberAssignment {
        [CmdletBinding()]param($AssignedPstnTargetId,$TelephoneNumber)
        if ($TelephoneNumber) { $fx.NumberReads++ }
        else { $fx.TargetReads++ }
        $fx.Assignments
    }
    function Set-CsPhoneNumberAssignment {
        [CmdletBinding()]param($Identity,$PhoneNumber,$PhoneNumberType,$AssignmentCategory)
        $fx.Writes++
        $fx.WriteIdentity = $Identity
        $fx.NumberReadsAtWrite = $fx.NumberReads
        if ($PSBoundParameters.ContainsKey('AssignmentCategory')) { $fx.BoundCategories++ }
        $fx.Assignments = @([pscustomobject]@{ TelephoneNumber = $PhoneNumber; NumberType = $PhoneNumberType; AssignmentCategory = $fx.ReadBackCategory; AssignedPstnTargetId = $fx.ReadBackTarget })
        if ($fx.AmbiguousError) { throw 'Synthetic connection reset after submission' }
    }
    foreach ($category in @('Primary','Private','Alternate','')) {
        $fx.Assignments = @([pscustomobject]@{ TelephoneNumber = "tel:$phone"; NumberType = 'DirectRouting'; AssignmentCategory = $category; AssignedPstnTargetId = $target.ObjectId })
        if ($category -eq 'Primary') {
            $outcome = Set-TeamsPhoneNumberSafe $target $phone DirectRouting -SkipConfirmation
            Assert-Equal 'NoChange' $outcome.Result
            Assert-Equal $true $outcome.Verified
        }
        else { Assert-Throws { Set-TeamsPhoneNumberSafe $target $phone DirectRouting -SkipConfirmation } 'category|incompatible' }
    }
    $fx.Assignments[0].AssignmentCategory = 'Primary'
    Assert-Throws { Set-TeamsPhoneNumberSafe $target $phone CallingPlan -SkipConfirmation } 'incompatible'
    Assert-Equal 0 $fx.Writes
    $fx.Assignments = @()
    $outcome = Set-TeamsPhoneNumberSafe $target $phone DirectRouting -SkipConfirmation
    Assert-Equal 'PendingPropagation' $outcome.Result
    Assert-Equal $false $outcome.Verified
    Assert-Equal 1 $fx.NumberReadsAtWrite 'Availability read immediately before write'

    $exact = '+12025550100'
    $fx.ReadBackCategory = 'Primary'
    $fx.ReadBackTarget = $otherId
    foreach ($ambiguous in @($false, $true)) {
        $fx.Assignments = @()
        $fx.AmbiguousError = $ambiguous
        $before = $fx.Writes
        $readsBefore = $fx.TargetReads
        $outcome = Set-TeamsPhoneNumberSafe $target $exact DirectRouting -SkipConfirmation -DeferAudit
        Assert-Equal 'VerificationFailed' $outcome.Result 'Equal number/type/category for another object must not verify'
        Assert-Equal $false $outcome.Verified
        Assert-Equal $null $outcome.Observed 'The other object is not an observation for the selected user'
        Assert-Equal ($before + 1) $fx.Writes 'Only one submission on an identity discrepancy'
        Assert-Equal ($readsBefore + 2) $fx.TargetReads 'Initial read and one terminal identity discrepancy'
        Assert-Equal $true ($outcome.Reason -match 'different.*(user|target|object)')
        if ($ambiguous) {
            Assert-Equal $null $outcome.WriteAccepted
            Assert-Equal $true ($outcome.Reason -match 'connection reset')
        }
        else { Assert-Equal $true $outcome.WriteAccepted }
    }

    $before = $fx.Writes
    Assert-Throws { Set-TeamsPhoneNumberSafe $target $exact DirectRouting -SkipConfirmation -DeferAudit } 'different.*(user|target|object)'
    Assert-Equal $before $fx.Writes 'Block an already inconsistent assignment before writing'
    $fx.Assignments = @()
    $fx.ReassignedUser = $true
    $readsBefore = $fx.TargetReads
    Assert-Throws { Set-TeamsPhoneNumberSafe $target $exact DirectRouting -SkipConfirmation -DeferAudit } 'identity mismatch'
    Assert-Equal $readsBefore $fx.TargetReads 'Do not query a replacement user''s phone configuration'
    Assert-Equal $before $fx.Writes 'Do not write to a replacement user'
    $fx.ReassignedUser = $false
    $fx.ReadBackTarget = $target.ObjectId
    $outcome = Set-TeamsPhoneNumberSafe $target $exact DirectRouting -SkipConfirmation -DeferAudit
    Assert-Equal 'SuccessAfterVerification' $outcome.Result 'A full match can still confirm an ambiguous write'
    Assert-Equal $true $outcome.Verified
    Assert-Equal $null $outcome.WriteAccepted
    Assert-Equal ($before + 1) $fx.Writes
    Assert-Equal $target.ObjectId $fx.WriteIdentity 'The verified stable object ID is used for the write'
    Assert-Equal 0 $fx.BoundCategories 'Primary writes must use the documented default category'

    # A diagnostic display value cannot override a decision, even if it equals the request.
    $sameText = "$exact|DirectRouting|Primary"
    $fx.StructuredWrites = 0
    $outcome = Invoke-TeamsVerifiedStep -Target $target -Action 'Fixture' -Step 'PrimaryPhoneNumber' `
        -InitialObservation @{ State=$sameText; Status='Different'; Reason='' } -Requested $sameText -MaximumChecks 1 -DeferAudit `
        -WriteAction { $fx.StructuredWrites++ } `
        -ReadState { @{ State=$sameText; Status='Conflict'; Reason='Synthetic conflict with equal display text' } }
    Assert-Equal 1 $fx.StructuredWrites 'Different must not short-circuit as NoChange'
    Assert-Equal 'PendingPropagation' $outcome.Result
    Assert-Equal $false $outcome.Verified 'Equal read-back text is not an explicit Match'
    $fx.Assignments = @()
    $fx.Writes = 0
    $script:TeamsPhoneNumberTypes = @('DirectRouting','CallingPlan','OperatorConnect')
    $script:TeamsVoiceRouteTypes = @('Local')
    $fx.Bundle = [pscustomobject]@{ TenantDialPlan = 'Dial'; VoiceRoutingPolicy = 'Route'; SbaPolicy = 'Sba' }
    $script:TeamsVoicePolicyMap = @{ A = @{ Local = $fx.Bundle }; B = @{ Local = $fx.Bundle } }
    $script:TeamsPolicyCache = @{ TenantDialPlans = @('Dial'); VoiceRoutingPolicies = @('Route'); SbaPolicies = @('Sba') }
    function Reload-TeamsPolicyDirectory { }
    function Get-TeamsVoicePolicyBundle { param($Site,$VoiceRouteType) $fx.Bundle }
    function Read-TeamsCsvPath { param($Purpose) Join-Path $OutputRoot 'input.csv' }
    function Confirm-Action { throw 'Preview must not prompt to apply' }
    @(
        [pscustomobject]@{ UserPrincipalName = 'a@example.com'; Site='A'; VoiceRouteType='Local'; PhoneNumber=$phone; PhoneNumberType='DirectRouting' }
        [pscustomobject]@{ UserPrincipalName = 'b@example.com'; Site='B'; VoiceRouteType='Local'; PhoneNumber=$phone; PhoneNumberType='CallingPlan' }
        [pscustomobject]@{ UserPrincipalName = 'c@example.com'; Site='A'; VoiceRouteType='Local'; PhoneNumber='+12025550123;ext=005'; PhoneNumberType='DirectRouting' }
        [pscustomobject]@{ UserPrincipalName = 'd@example.com'; Site='B'; VoiceRouteType='Local'; PhoneNumber=''; PhoneNumberType='' }
    ) | Export-Csv -LiteralPath (Read-TeamsCsvPath) -NoTypeInformation
    $BulkPreviewOnly = $true
    Invoke-BulkTeamsVoiceAssignment
    $rows = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter '*Preflight*').FullName)
    Assert-Equal 'Failed,Failed,Ready,Ready' (@($rows | ForEach-Object Status) -join ',')
    Assert-Equal $true ($rows[0].Message -match 'rows 2, 3')
    Assert-Equal $true ($rows[1].Message -match 'rows 2, 3')
    Assert-Equal 0 $fx.Writes
    Write-Host 'A07 counters: five category/type fixtures, one category-mismatch read-back, two wrong-target read-backs (one write each), two inconsistent pre-write targets blocked, equal text without Match ignored, two duplicate-number rows blocked.'
}
Test-Case A08 {
    $script:KnownTeamsMeetingPolicies = @('Existing','Change')
    $script:DeprecatedTeamsMeetingPolicies = @()
    $script:TeamsPolicyCache = [pscustomobject]@{ MeetingPolicies = @('Tag:Existing','Tag:Change') }
    $fx = @{ Writes = 0; Users = @{}; RejectSecond = $false }
    foreach ($alias in @('one','two','three')) { $fx.Users["$alias@example.com"] = New-TeamsUserFixture $alias }
    function Reload-TeamsPolicyDirectory { }
    function Read-TeamsCsvPath { param($Purpose) Join-Path $OutputRoot 'input.csv' }
    function Confirm-Action { param($Prompt,$Default) $true }
    function Get-CsOnlineUser { [CmdletBinding()]param($Identity) $fx.Users[$Identity] }
    function Get-CsUserPolicyAssignment {
        [CmdletBinding()]param($Identity,$PolicyType)
        [pscustomobject]@{ PolicyName = 'Inherited'; PolicySource = @([pscustomobject]@{ AssignmentType = 'Group'; PolicyName = 'Inherited' }) }
    }
    function Grant-CsTeamsMeetingPolicy {
        [CmdletBinding()]param($Identity,$PolicyName)
        $fx.Writes++
        if ($fx.RejectSecond -and $fx.Writes -eq 2) { throw '403 Access denied' }
        $fx.Users[$Identity].TeamsMeetingPolicy = $PolicyName
    }
    $inputRows = @('one','two','three' | ForEach-Object { [pscustomobject]@{ UserPrincipalName = "$_@example.com"; TeamsMeetingPolicy = 'Existing' } })
    $inputRows | Export-Csv -LiteralPath (Read-TeamsCsvPath) -NoTypeInformation
    Invoke-BulkTeamsMeetingPolicyAssignment
    Assert-Equal 0 $fx.Writes
    $first = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter '*BulkResults*').FullName)
    Assert-Equal 3 @($first | Where-Object Result -eq 'NoChange').Count
    foreach ($row in $inputRows) { $row.TeamsMeetingPolicy = 'Change' }
    $inputRows[0].TeamsMeetingPolicy = 'Global'
    $inputRows | Export-Csv -LiteralPath (Read-TeamsCsvPath) -NoTypeInformation
    $fx.RejectSecond = $true
    $script:clock = $script:clock.AddSeconds(1)
    Invoke-BulkTeamsMeetingPolicyAssignment
    $second = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter '*BulkResults*' | Sort-Object Name | Select-Object -Last 1).FullName)
    Assert-Equal 2 $fx.Writes
    Assert-Equal 'Success,Failed,NotAttempted' (@($second | ForEach-Object Result) -join ',')
    Assert-Equal '2,3,4' (@($second | ForEach-Object RowNumber) -join ',')
    Assert-Equal 'None (clear direct)' $second[0].RequestedPolicy
    $preflight = @(Import-Csv -LiteralPath (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter '*BulkPreflight*' | Sort-Object Name | Select-Object -Last 1).FullName)
    Assert-Equal 'Inherited' $preflight[0].CurrentEffective
    $inputRows[0].TeamsMeetingPolicy = ''
    $inputRows | Export-Csv -LiteralPath (Read-TeamsCsvPath) -NoTypeInformation
    $script:clock = $script:clock.AddSeconds(1)
    Invoke-BulkTeamsMeetingPolicyAssignment
    Assert-Equal 2 $fx.Writes
    Write-Host 'A08 counters: three matching direct policies, zero grants; second run two grants attempted, third row NotAttempted.'
}
Test-Case C01 {
    $fx = @{ Users = @{}; UserReads = 0; PolicyReads = 0; DefinitionReads = 0; Phones = 0 }
    foreach ($alias in @('left','right')) { $fx.Users["$alias@example.com"] = New-TeamsUserFixture $alias $null }
    $left = New-TeamsTargetFromOnlineUser $fx.Users['left@example.com'] 'left@example.com'
    $right = New-TeamsTargetFromOnlineUser $fx.Users['right@example.com'] 'right@example.com'
    function Get-CsOnlineUser { [CmdletBinding()]param($Identity) $fx.UserReads++; $fx.Users[$Identity] }
    function Get-CsPhoneNumberAssignment { [CmdletBinding()]param($AssignedPstnTargetId) $fx.Phones++; $null }
    function Get-CsUserPolicyAssignment {
        [CmdletBinding()]param($Identity,$PolicyType)
        if ($PolicyType) { throw 'Unexpected per-policy read' }
        $fx.PolicyReads++
        if ($Identity -eq 'left@example.com') {
            [pscustomobject]@{ PolicyType='TeamsMeetingPolicy'; PolicyName='Inherited'; PolicySource=@([pscustomobject]@{ AssignmentType='Group'; PolicyName='Inherited'; Reference='synthetic-group' }) }
        }
        [pscustomobject]@{ PolicyType='CallingLineIdentity'; PolicyName='SharedCaller'; PolicySource=@([pscustomobject]@{ AssignmentType='Direct'; PolicyName='SharedCaller' }) }
    }
    function Get-CsCallingLineIdentity {
        [CmdletBinding()]param($Identity)
        Assert-Equal 'SharedCaller' $Identity
        $fx.DefinitionReads++
        [pscustomobject]@{ Identity='Tag:SharedCaller'; CallingIDSubstitute='LineUri'; EnableUserOverride=$false }
    }
    $cache = @{}
    $a = Get-TeamsUserComparisonSnapshot $left '' $cache
    $b = Get-TeamsUserComparisonSnapshot $right '' $cache
    $rows = @(Compare-TeamsUserSnapshots $a $b)
    Assert-Equal 'Same' ($rows | Where-Object Field -eq 'TeamsMeetingPolicy direct').Comparison
    Assert-Equal 'Different' ($rows | Where-Object Field -eq 'TeamsMeetingPolicy effective').Comparison
    $sources = $rows | Where-Object Field -eq 'TeamsMeetingPolicy assignment sources'
    Assert-Equal 'Different' $sources.Comparison; Assert-Equal 'Group: Inherited (synthetic-group)' $sources.LeftValue
    Assert-Equal 'Unknown' ($rows | Where-Object Field -eq 'EnterpriseVoiceEnabled').Comparison
    Assert-Equal 'Unknown' ($rows | Where-Object Field -eq 'Caller ID BlockIncomingPstnCallerID').Comparison
    Assert-Equal 2 $fx.UserReads; Assert-Equal 2 $fx.PolicyReads; Assert-Equal 1 $fx.DefinitionReads; Assert-Equal 2 $fx.Phones
    $export = Export-TeamsBulkRows $rows 'TeamsUserComparison'
    $data = @(Import-Csv -LiteralPath $export)
    Assert-Equal $rows.Count $data.Count
    Assert-Equal 'left@example.com' $data[0].LeftIdentity
    Assert-Equal $true ($data[0].LeftObservedAtLocal -match '[+-]\d\d:\d\d$')
    Write-Host 'C01 counters: 2 live users, 2 all-policy reads, 2 phone reads, 1 shared caller-ID definition.'
}
Test-Case C02 {
    $a = New-TeamsTargetFromOnlineUser (New-TeamsUserFixture left) 'left@example.com'
    $b = New-TeamsTargetFromOnlineUser (New-TeamsUserFixture right) 'right@example.com'
    $fx = @{ Dialed = @() }
    Assert-Equal 'Unavailable' (Get-TeamsDialNormalization $a '0042').Status
    function Test-CsEffectiveTenantDialPlan {
        [CmdletBinding()]param($Identity,$DialedNumber)
        $fx.Dialed += $DialedNumber
        [pscustomobject]@{
            TranslatedNumber = if ($Identity -eq 'left@example.com') { '+12025550042' } else { '+442079460042' }
            MatchingRule = [pscustomobject]@{ Name = 'Synthetic Rule' }
        }
    }
    $left = Get-TeamsDialNormalization $a '0042'
    $right = Get-TeamsDialNormalization $b '0042'
    Assert-Equal '+12025550042' $left.Number; Assert-Equal '+442079460042' $right.Number
    Assert-Equal 'Synthetic Rule' $right.Rule; Assert-Equal '0042,0042' ($fx.Dialed -join ',')
    Write-Host 'C02 counters: identical input sent to two normalization simulations, zero calls or changes.'
}
Test-Case C03 {
    $fx = @{ Users = @{}; Denied = $false }
    foreach ($alias in @('left','right')) { $fx.Users["$alias@example.com"] = New-TeamsUserFixture $alias $null }
    $a = New-TeamsTargetFromOnlineUser $fx.Users['left@example.com'] 'left@example.com'
    $b = New-TeamsTargetFromOnlineUser $fx.Users['right@example.com'] 'right@example.com'
    function Get-CsOnlineUser { [CmdletBinding()]param($Identity) $fx.Users[$Identity] }
    function Get-CsPhoneNumberAssignment {
        [CmdletBinding()]param($AssignedPstnTargetId)
        if ($AssignedPstnTargetId -eq 'right@example.com' -and $fx.Denied) { throw 'Access denied' }
        $records = @(
            [pscustomobject]@{ TelephoneNumber='tel:+12025550100;EXT=001'; AssignmentCategory='Primary'; NumberType='DirectRouting'; AssignedPstnTargetId=$fx.Users[$AssignedPstnTargetId].Identity }
            [pscustomobject]@{ TelephoneNumber='+12025550123'; AssignmentCategory='Alternate'; NumberType='CallingPlan'; AssignedPstnTargetId=$fx.Users[$AssignedPstnTargetId].Identity }
        )
        if ($AssignedPstnTargetId -eq 'right@example.com') { [array]::Reverse($records) }
        $records
    }
    $cache = @{}
    $left = Get-TeamsUserComparisonSnapshot $a '' $cache
    $right = Get-TeamsUserComparisonSnapshot $b '' $cache
    Assert-Equal 'Same' (Compare-TeamsUserSnapshots $left $right | Where-Object Field -eq 'PhoneAssignments').Comparison
    $fx.Denied = $true
    $right = Get-TeamsUserComparisonSnapshot $b '' $cache
    $diff = Compare-TeamsUserSnapshots $left $right | Where-Object Field -eq 'PhoneAssignments'
    Assert-Equal 'Unknown' $diff.Comparison; Assert-Equal $true ($diff.Reason -match 'Access denied')
    Assert-Throws { Compare-TeamsUserSnapshots $left $left } 'distinct Teams users'
}
Test-Case D01 {
    $script:KnownTeamsMeetingPolicies = @('Existing','Named')
    $script:DeprecatedTeamsMeetingPolicies = @()
    $script:TeamsPhoneNumberTypes = @('DirectRouting','CallingPlan','OperatorConnect')
    $script:TeamsVoiceRouteTypes = @('Local')
    $script:TeamsPolicyCache = [pscustomobject]@{ MeetingPolicies=@('Tag:Existing','Tag:Named'); TenantDialPlans=@('Dial'); VoiceRoutingPolicies=@('Route'); SbaPolicies=@('Sba') }
    $fx = @{ User=New-TeamsUserFixture 'name'; Input=(Join-Path $OutputRoot 'input.csv'); Phone=@(); Writes=@(); Confirm=$false; RejectWrites=$false }
    $fx.User.TenantDialPlan = ''
    $fx.User.OnlineVoiceRoutingPolicy = ''
    $script:TeamsVoicePolicyMap = @{ A = @{ Local = [pscustomobject]@{ Site='A';VoiceRouteType='Local';TenantDialPlan='Dial';VoiceRoutingPolicy='Route';SbaPolicy='Sba' } } }
    function Reload-TeamsPolicyDirectory { }
    function Read-TeamsCsvPath { param($Purpose) $fx.Input }
    function Confirm-Action { param($Prompt,$Default) $fx.Confirm }
    function Get-CsOnlineUser { [CmdletBinding()]param($Identity) Assert-Equal 'name@example.com' $Identity; $fx.User }
    function Get-CsPhoneNumberAssignment { [CmdletBinding()]param($TelephoneNumber,$AssignedPstnTargetId) $fx.Phone }
    function Set-CsPhoneNumberAssignment {
        [CmdletBinding()]param($Identity,$PhoneNumber,$PhoneNumberType,$AssignmentCategory)
        if ($fx.RejectWrites) { throw 'Unexpected write' }
        $fx.Writes += 'Phone'
        $fx.Phone = @([pscustomobject]@{ TelephoneNumber=$PhoneNumber; NumberType=$PhoneNumberType; AssignmentCategory='Primary'; AssignedPstnTargetId=$fx.User.Identity })
    }
    function Grant-CsTeamsMeetingPolicy {
        [CmdletBinding()]param($Identity,$PolicyName)
        if ($fx.RejectWrites) { throw 'Unexpected write' }
        $fx.Writes += 'Meeting'; $fx.User.TeamsMeetingPolicy = $PolicyName
    }
    function Grant-CsTenantDialPlan {
        [CmdletBinding()]param($Identity,$PolicyName)
        if ($fx.RejectWrites) { throw 'Unexpected write' }
        $fx.Writes += 'Dial'; $fx.User.TenantDialPlan = $PolicyName
    }
    function Grant-CsOnlineVoiceRoutingPolicy {
        [CmdletBinding()]param($Identity,$PolicyName)
        if ($fx.RejectWrites) { throw 'Unexpected write' }
        $fx.Writes += 'Routing'; throw '403 denied'
    }
    $imports = @(
        @{ Command='Invoke-BulkTeamsMeetingPolicyAssignment'; Row=[pscustomobject]@{ UserPrincipalName='name@example.com'; TeamsMeetingPolicy='Global' } }
        @{ Command='Invoke-BulkTeamsVoiceAssignment'; Row=[pscustomobject]@{ UserPrincipalName='name@example.com'; Site='A'; VoiceRouteType='Local'; PhoneNumber='+12025550123;ext=002';PhoneNumberType='CallingPlan' } }
    )
    foreach ($import in $imports) {
        $import.Row | Export-Csv -LiteralPath $fx.Input -NoTypeInformation
        $count = $fx.Writes.Count
        $fx.RejectWrites=$true; $BulkPreviewOnly=$true
        & $import.Command 6>$null
        $BulkPreviewOnly=$false; $fx.Confirm=$false
        & $import.Command 6>$null
        Assert-Equal $count $fx.Writes.Count
        $fx.RejectWrites=$false; $fx.Confirm=$true
        & $import.Command 6>$null
    }
    Assert-Equal 'Meeting,Phone,Dial,Routing' ($fx.Writes -join ',')
    $paths = @(Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'Batch-Steps-v1*')
    Assert-Equal 2 $paths.Count
    $all = @(foreach ($p in $paths) {
        $ledger = @(Import-ToolkitBatchLedger $p.FullName)
        $recheck = @(Import-Csv -LiteralPath (Invoke-ToolkitBatchRecheck $p.FullName -IncludeVerified))
        Assert-Equal $ledger.Count $recheck.Count
        Assert-Equal 0 @($recheck | Where-Object RecheckStatus -notin @('NowMatches','StillDifferent')).Count
        $ledger
    })
    Assert-Equal 5 $all.Count
    Assert-Equal 4 $fx.Writes.Count 'Recheck sent no writes'
    Assert-Equal '' ($all | Where-Object Step -eq TeamsMeetingPolicy).RequestedValue
    Assert-Equal '+12025550123;ext=002|CallingPlan|Primary' ($all | Where-Object Step -eq PrimaryPhoneNumber).RequestedValue
    Assert-Equal 'Success,Success,Failed,NotAttempted' (@($all | Where-Object Operation -eq TeamsVoice).Result -join ',')
    Assert-BatchAuditRoundTrip $all
    Write-Host 'D01 Teams counters: 2 import types, 5 ledger steps, 4 mocked apply writes, 0 preview/cancellation/recheck writes.'
}
Test-Case D02 {
    $script:TeamsPhoneNumberTypes = @('DirectRouting','CallingPlan','OperatorConnect')
    $script:TeamsVoiceRouteTypes = @('Local')
    $script:TeamsPolicyCache = [pscustomobject]@{ TenantDialPlans=@('Dial'); VoiceRoutingPolicies=@('Route'); SbaPolicies=@('Sba') }
    $script:TeamsVoicePolicyMap = @{ A = @{ Local = [pscustomobject]@{ Site='A';VoiceRouteType='Local';TenantDialPlan='Dial';VoiceRoutingPolicy='Route';SbaPolicy='Sba' } } }
    $user = New-TeamsUserFixture first
    $user.Identity = '11111111-1111-1111-1111-111111111111'
    $otherId = '22222222-2222-2222-2222-222222222222'
    $fx = @{ Input=(Join-Path $OutputRoot 'input.csv'); State='WrongTarget'; ReassignedUser=$false; Writes=0; PhoneReads=0 }
    function Reload-TeamsPolicyDirectory { }
    function Read-TeamsCsvPath { param($Purpose) $fx.Input }
    function Confirm-Action { param($Prompt,$Default) $true }
    function Get-CsOnlineUser {
        [CmdletBinding()]param($Identity)
        Assert-Equal 'first@example.com' $Identity
        if ($fx.ReassignedUser) { [pscustomobject]@{ UserPrincipalName=$user.UserPrincipalName; Identity=$otherId } }
        else { $user }
    }
    function Get-CsPhoneNumberAssignment {
        [CmdletBinding()]param($TelephoneNumber,$AssignedPstnTargetId)
        $fx.PhoneReads++
        if ($TelephoneNumber) { Assert-Equal '+12025550100' $TelephoneNumber }
        else { Assert-Equal 'first@example.com' $AssignedPstnTargetId }
        if ($fx.State -eq 'Free') { return }
        [pscustomobject]@{
            TelephoneNumber='+12025550100'; NumberType='DirectRouting'
            AssignmentCategory=if ($fx.State -eq 'Secondary') { 'Alternate' } else { 'Primary' }
            AssignedPstnTargetId=if ($fx.State -eq 'WrongTarget') { $otherId } else { $user.Identity }
        }
    }
    function Set-CsPhoneNumberAssignment {
        [CmdletBinding()]param($Identity,$PhoneNumber,$PhoneNumberType,$AssignmentCategory)
        $fx.Writes++
        $fx.State = 'WrongTarget'
    }
    [pscustomobject]@{ UserPrincipalName='first@example.com'; Site='A'; VoiceRouteType='Local'; PhoneNumber='+12025550100';PhoneNumberType='DirectRouting' } |
        Export-Csv -LiteralPath $fx.Input -NoTypeInformation
    Invoke-BulkTeamsVoiceAssignment
    Assert-Equal 0 $fx.Writes 'An inconsistent preflight blocks the batch'
    Assert-Equal 0 @(Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'Batch-Steps-v1*').Count

    $fx.State = 'Free'
    Invoke-BulkTeamsVoiceAssignment
    Assert-Equal 1 $fx.Writes
    $ledgerPath = (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter 'Batch-Steps-v1*').FullName
    $resultPath = (Get-ChildItem -LiteralPath $script:ExportDirectory -Filter '*BulkResults*').FullName
    $before = @(Get-FileHash -LiteralPath $ledgerPath,$resultPath,$script:AuditPath | ForEach-Object Hash)
    $reportPath = Invoke-ToolkitBatchRecheck $ledgerPath -IncludeVerified
    $rechecked = Import-Csv -LiteralPath $reportPath | Where-Object Step -eq PrimaryPhoneNumber
    Assert-Equal 'IdentityMismatch' $rechecked.RecheckStatus 'Equal number/type/category on another user is not NowMatches'
    Assert-Equal 'VerificationFailed' $rechecked.OriginalResult
    Assert-Equal 'null' $rechecked.CurrentObserved
    Assert-Equal 3 @(Import-Csv -LiteralPath $ledgerPath | Where-Object Result -eq NotAttempted).Count 'Do not continue voice-policy writes'
    Assert-Equal 'False' (Import-Csv -LiteralPath $resultPath).Verified

    foreach ($state in @('Secondary','Match')) {
        $fx.State = $state
        $observed = Import-Csv -LiteralPath (Invoke-ToolkitBatchRecheck $ledgerPath) | Where-Object Step -eq PrimaryPhoneNumber
        $expected = if ($state -eq 'Match') { 'NowMatches' } else { 'StillDifferent' }
        Assert-Equal $expected $observed.RecheckStatus
        Assert-Equal $rechecked.CorrelationId $observed.CorrelationId
    }
    $fx.ReassignedUser = $true
    $readsBefore = $fx.PhoneReads
    $replacement = Import-Csv -LiteralPath (Invoke-ToolkitBatchRecheck $ledgerPath) | Where-Object Step -eq PrimaryPhoneNumber
    Assert-Equal 'IdentityMismatch' $replacement.RecheckStatus
    Assert-Equal $readsBefore $fx.PhoneReads 'Recheck must not query the replacement user''s phone'
    Assert-Equal 1 $fx.Writes 'None of the rechecks issued a write'
    $after = @(Get-FileHash -LiteralPath $ledgerPath,$resultPath,$script:AuditPath | ForEach-Object Hash)
    Assert-Equal ($before -join ',') ($after -join ',') 'Original ledger, results and audit are unchanged'
    Write-Host 'D02 Teams counters: 1 mocked apply write; 4 exported read-only rechecks (2 identity mismatches, 1 still different, 1 matching); 0 recheck writes.'
}
function Initialize-TeamsQuickFixture {
    $script:TeamsPolicyCache = $null
    $script:TeamsUserDirectory = $null
    $script:TeamsUserDirectoryCache = $null
    $script:TeamsPolicyCacheSchemaVersion = 2
    $script:TeamsUserDirectoryCacheSchemaVersion = 1
    $script:TeamsPolicyCacheVariableName = 'ToolkitOfflineTeamsQuickPolicies'
    $script:TeamsUserDirectoryCacheVariableName = 'ToolkitOfflineTeamsQuickUsers'
    $script:MaximumDisplayedTeamsUserCandidates = 20
}
Test-Case E01 {
    Initialize-TeamsQuickFixture
    $QuickLookup = $true
    $VoicePolicyMapPath = ''
    $fx = @{ Module=0; Connect=0; Full=0; Exact=0; Phone=0; Policies=0; User=New-TeamsUserFixture pilot }
    function Initialize-TeamsModule { $fx.Module++; $true }
    function Connect-TeamsService { $fx.Connect++; $script:Administrator='operator@example.com'; $true }
    function Get-CsTenant { [CmdletBinding()]param() [pscustomobject]@{ TenantId=$script:TeamsTenantId } }
    function Get-CsOnlineUser {
        [CmdletBinding()]param($Identity,[uint32]$ResultSize,$Properties,[switch]$SkipUserPolicies)
        if ($Identity) {
            $fx.Exact++
            if ($Identity -in @('pilot@example.com','sip:pilot@example.com',$fx.User.Identity)) { $fx.User }
        }
        else { Assert-Equal 2147483647 $ResultSize; $fx.Full++; $fx.User }
    }
    function Get-CsPhoneNumberAssignment {
        [CmdletBinding()]param($TelephoneNumber)
        $fx.Phone++
        [pscustomobject]@{ TelephoneNumber='tel:+12025550100'; AssignmentCategory='Primary'; NumberType='DirectRouting'; AssignedPstnTargetId=$fx.User.Identity }
    }
    function Get-CsTeamsMeetingPolicy { [CmdletBinding()]param(); $fx.Policies++; [pscustomobject]@{Identity='Global'} }
    function Get-CsTenantDialPlan { [CmdletBinding()]param(); $fx.Policies++ }
    function Get-CsOnlineVoiceRoutingPolicy { [CmdletBinding()]param(); $fx.Policies++ }
    function Get-CsTeamsSurvivableBranchAppliancePolicy { [CmdletBinding()]param(); $fx.Policies++ }
    function Confirm-Action { param($Prompt,$Default) $true }
    function Read-Host { param($Prompt) '0' }
    try {
        Start-M365TeamsAdmin
        Assert-Equal 1 $fx.Module; Assert-Equal 0 $fx.Full; Assert-Equal 0 $fx.Policies
        Assert-Equal 'pilot@example.com' (Resolve-TeamsUser 'pilot@example.com').Identity
        Assert-Equal 'pilot@example.com' (Resolve-TeamsUser $fx.User.Identity).Identity
        Assert-Equal 'pilot@example.com' (Resolve-TeamsUser 'sip:pilot@example.com').Identity
        Assert-Equal $null (Resolve-TeamsUser 'missing@example.com')
        Assert-Equal 'pilot@example.com' (Resolve-TeamsUserByPhoneNumber '+12025550100').Identity
        Assert-Equal 5 $fx.Exact; Assert-Equal 1 $fx.Phone
        Assert-Equal 0 $fx.Full; Assert-Equal 0 $fx.Policies
        Assert-Equal 'pilot@example.com' (Resolve-TeamsUser 'pil').Identity
        Assert-Equal 'pilot@example.com' (Resolve-TeamsUser 'ilo').Identity
        Assert-Equal 1 $fx.Full
        Assert-Equal $true (Initialize-TeamsPolicyDirectory)
        Assert-Equal $true (Initialize-TeamsPolicyDirectory)
        Assert-Equal 4 $fx.Policies
        Write-Host 'E01 Teams counters: zero full reads at startup or exact UPN/SIP/GUID/phone paths; one user load and one four-query policy load.'
    }
    finally { Remove-Variable -Scope Global -Name $script:TeamsPolicyCacheVariableName,$script:TeamsUserDirectoryCacheVariableName -ErrorAction SilentlyContinue }
}
Test-Case E02 {
    Initialize-TeamsQuickFixture
    $VoicePolicyMapPath = ''
    $fx = @{ Full=0; Policy=0; User=New-TeamsUserFixture pilot }
    function Initialize-TeamsModule { $true }
    function Connect-TeamsService { $script:Administrator='operator@example.com'; $true }
    function Get-CsTenant { [CmdletBinding()]param() [pscustomobject]@{ TenantId=$script:TeamsTenantId } }
    function Get-CsOnlineUser { [CmdletBinding()]param($Identity,[uint32]$ResultSize); $fx.Full++; $fx.User }
    function Get-CsTeamsMeetingPolicy { [CmdletBinding()]param(); $fx.Policy++; [pscustomobject]@{Identity='Global'} }
    function Get-CsTenantDialPlan { [CmdletBinding()]param() }
    function Get-CsOnlineVoiceRoutingPolicy { [CmdletBinding()]param() }
    function Get-CsTeamsSurvivableBranchAppliancePolicy { [CmdletBinding()]param() }
    function Read-Host { param($Prompt) '0' }
    function Confirm-Action { param($Prompt,$Default) $true }
    try {
        Start-M365TeamsAdmin
        Assert-Equal 1 $fx.Full; Assert-Equal 1 $fx.Policy
        $QuickLookup=$true; $RefreshCache=$true
        $script:TeamsPolicyCache=$null; $script:TeamsUserDirectory=$null
        Start-M365TeamsAdmin
        Assert-Equal 2 $fx.Full; Assert-Equal 2 $fx.Policy
        $RefreshCache=$false; $Fresh=$true
        $script:TeamsPolicyCache=$null; $script:TeamsUserDirectory=$null
        Start-M365TeamsAdmin
        Assert-Equal 2 $fx.Full; Assert-Equal 2 $fx.Policy
        Assert-Equal $true (Initialize-TeamsPolicyDirectory)
        Assert-Equal $true (Ensure-TeamsUserDirectory)
        Assert-Equal 3 $fx.Full; Assert-Equal 3 $fx.Policy
        Test-StandaloneMissingModuleAndProfile 'Teams' 'MicrosoftTeams'
    }
    finally { Remove-Variable -Scope Global -Name $script:TeamsPolicyCacheVariableName,$script:TeamsUserDirectoryCacheVariableName -ErrorAction SilentlyContinue }
}
Test-Case E03 {
    Initialize-TeamsQuickFixture
    $QuickLookup = $true
    $fx = @{ Keys=New-Object System.Collections.Queue; User=New-TeamsUserFixture pilot; Full=0; Exact=0 }
    function Connect-TeamsService { $true }
    function Get-CsOnlineUser {
        [CmdletBinding()]param($Identity,[uint32]$ResultSize)
        if (-not $Identity) { $fx.Full++; throw 'Access denied reading directory' }
        $fx.Exact++
        if ($Identity -eq 'denied@example.com') { throw 'Access denied' }
        $fx.User
    }
    function Read-Host { param($Prompt) if (-not $fx.Keys.Count) { throw "Unexpected prompt: $Prompt" }; $fx.Keys.Dequeue() }
    $fx.Keys.Enqueue('no')
    Assert-Equal $null (Resolve-TeamsUser 'partial')
    Assert-Equal 0 $fx.Full
    $fx.Keys.Enqueue('yes')
    Assert-Throws { Resolve-TeamsUser 'partial' } 'Access denied'
    Assert-Equal 'pilot@example.com' (Resolve-TeamsUser 'pilot@example.com').Identity
    foreach ($key in @('1','pilot@example.com','5','00','7','denied@example.com','0','0')) { $fx.Keys.Enqueue($key) }
    Invoke-TeamsAdministrationMenu
    Assert-Equal 0 $fx.Keys.Count
    Assert-Equal 1 $fx.Full; Assert-Equal 3 $fx.Exact
}
