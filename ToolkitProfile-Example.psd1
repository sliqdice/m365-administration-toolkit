@{
    # Relative paths are resolved from the folder containing this profile.
    OutputRoot = 'Output'

    # Exchange: omit either key to choose an address or owner interactively.
    PreferredCreationDomain = 'example.com'
    DefaultDistributionGroupOwner = 'groups-owner@example.com'

    # Teams: names must match your tenant. The mapping is only used for bulk voice.
    ApprovedMeetingPolicies = @('Example Staff Meetings')
    DeprecatedMeetingPolicies = @()
    VoicePolicyMapPath = 'TeamsVoicePolicyMap.csv'

    # SharePoint Online: replace the example endpoint before connecting.
    SharePointAdminUrl = 'https://example-tenant-admin.sharepoint.com'
}
