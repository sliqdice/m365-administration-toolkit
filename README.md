# M365 Administration Toolkit

Three standalone tools for Microsoft 365 administrators, built for Windows PowerShell 5.1. Use a fresh PowerShell window for each service and sign in with the least privileges needed for the intended task.

| Script | Service module |
| --- | --- |
| `M365-Exchange-Admin.ps1` | `ExchangeOnlineManagement` |
| `M365-Teams-Admin.ps1` | `MicrosoftTeams` |
| `M365-SharePoint-Admin.ps1` | `Microsoft.Online.SharePoint.PowerShell` |

Install the relevant module separately. Each script uses the highest installed version of its service module and does not install it automatically.

## Start

```powershell
# Run each command separately in a fresh Windows PowerShell 5.1 window.
.\M365-Exchange-Admin.ps1
.\M365-Teams-Admin.ps1
.\M365-SharePoint-Admin.ps1 -SharePointAdminUrl 'https://example-tenant-admin.sharepoint.com'
```

- **Exchange Online:** Search recipients, inspect delegation and mail flow, or use the supported management and CSV workflows. The creation wizard reads the live accepted domains and lets you select one. Specify `-PreferredCreationDomain` or `-DefaultDistributionGroupOwner` only if you want a local default.
- **Teams:** Confirm the displayed connected tenant ID. For meeting policies, open a user and select from the tenant policy list. To assign voice policies, open the user’s **Teams phone and voice administration** menu and select **Choose and assign tenant voice policies**. The picker refreshes the tenant directory, lists named dial plans, voice routing and SBA policies separately, and validates the selected policies again before writing. Press **Enter** to leave a setting unchanged or **0** to cancel. There is no location or policy-name guessing.
- **SharePoint Online:** Supply the exact SharePoint admin URL for the tenant you intend to manage. The toolkit connects to that endpoint before opening the site and OneDrive administration menu.

## Bulk assignments

Use the CSV templates as schemas. For bulk Teams meeting policy changes, supply tenant-approved named policies with `-ApprovedMeetingPolicies`; unclassified or deprecated policies are blocked from bulk assignment. Use `-DeprecatedMeetingPolicies` to flag policies in the interactive selector.

For bulk Teams voice actions using `Site` and `VoiceRouteType`, copy `TeamsVoicePolicyMap-Example.csv` into `local/` and replace the example names with your own policy names, one row per site/route combination. Supply the file using `-VoicePolicyMapPath`, for example:

```powershell
.\M365-Teams-Admin.ps1 -VoicePolicyMapPath '.\local\TeamsVoicePolicyMap.csv'
```

Tenant data, admin settings, exports and audit logs should stay out of Git. The default output path is `Output/` alongside the scripts. Use `-OutputRoot` to put it in another approved location.

## Validation status

GitHub Actions checks syntax and offline startup on Windows PowerShell 5.1. The workflow does not exercise Microsoft 365 sign-in or live writes. See the [release validation checklist](RELEASE-VALIDATION.md) and the service-specific checklists for tenant validation. Bulk group and voice results distinguish pending propagation from verified completion. A OneDrive quota reset is recorded as accepted but unverified because a subsequent quota read alone cannot prove the reset took effect.

## License

[MIT](LICENSE)
