# M365 Administration Toolkit

An interactive Windows PowerShell 5.1 toolkit for day-to-day administration of **Exchange Online, Microsoft Teams, and SharePoint Online**. Use it to investigate a recipient, user, site, or mail delivery issue; make supported administrative changes; or process a batch from a CSV.

The three scripts are standalone. Run each service in its own fresh PowerShell window so its module, sign-in session, and in-memory cache stay separate. The toolkit uses the standard Microsoft service modules and does not require Microsoft Graph or PnP PowerShell.

> **Testing build:** This README describes the corrective [v1.5.1 testing pre-release](https://github.com/sliqdice/m365-administration-toolkit/releases/tag/v1.5.1). The latest stable release linked below is a separate download.

[Download the latest stable release](https://github.com/sliqdice/m365-administration-toolkit/releases/latest) · [Features](#what-each-tool-does) · [Local profiles](#local-profiles) · [CSV operations](#bulk-csv-operations) · [Troubleshooting](#troubleshooting)

## Quick start

1. On Windows, download the stable release ZIP and extract it to a folder where you can write audit logs and exports. The release includes a SHA-256 file; compare its hash with `Get-FileHash -Algorithm SHA256 -LiteralPath '<path-to-zip>'`.
2. Open **Windows PowerShell 5.1** (`powershell.exe`). Open a separate window for each service you intend to use.
3. Install only the modules you need. The toolkit uses an already loaded service module or selects the highest installed version. If the module is missing, you can install it when prompted or use the manual command below.

   | Script | Module | Installation |
   | --- | --- | --- |
   | [`M365-Exchange-Admin.ps1`](M365-Exchange-Admin.ps1) | `ExchangeOnlineManagement` | `Install-Module ExchangeOnlineManagement -Scope CurrentUser` |
   | [`M365-Teams-Admin.ps1`](M365-Teams-Admin.ps1) | `MicrosoftTeams` | `Install-Module MicrosoftTeams -Scope CurrentUser` |
   | [`M365-SharePoint-Admin.ps1`](M365-SharePoint-Admin.ps1) | `Microsoft.Online.SharePoint.PowerShell` | `Install-Module Microsoft.Online.SharePoint.PowerShell -Scope CurrentUser` |

4. From the extracted folder, run the relevant script and sign in through the service module. Use an account with the permissions required for the operation. The toolkit does not grant roles or override tenant access policies.

If a module is missing, press **Y** to install it for the **current user**, import it in the same PowerShell window, and continue startup. Press **N** or **Enter** to quit without installing or signing in. PowerShell may prompt for package-provider or repository approval. If installation fails, the tool stops and displays the error; use your approved module source and try again.

```powershell
# Run only one of these per Windows PowerShell window.
.\M365-Exchange-Admin.ps1
.\M365-Teams-Admin.ps1
.\M365-SharePoint-Admin.ps1 -SharePointAdminUrl 'https://example-tenant-admin.sharepoint.com'
```

Replace the example SharePoint URL with the exact admin URL for your tenant. If you omit the URL and it is not in a profile, the SharePoint tool asks for it. Confirm the account and tenant before applying changes. In the menus, **`0`** goes back, cancels, or exits according to context; **`00`** returns to the current service’s main menu where offered.

Add `-QuickLookup` to sign in without preloading full directories. Use a complete SMTP address or GUID in Exchange, UPN/SIP/GUID or exact phone number in Teams, or complete HTTPS site URL in SharePoint. An exact miss does not start a directory scan; enter a partial name or fragment explicitly to search the directory. A policy picker, directory-based report or manual refresh can still load data. `-RefreshCache` takes precedence and eagerly loads fresh directories. `-Fresh -QuickLookup` ignores the profile and starts the first required directory load fresh. Without `-QuickLookup`, startup remains eager.

## What each tool does

### Exchange Online

- **Recipient search and inspection:** Find user or shared mailboxes, distribution groups, mail-enabled security groups, mail users, and mail contacts. Inspect supported recipient properties, permissions, addresses, and group membership; export results to CSV.
- **Mailbox administration:** Manage supported Full Access, Send As, Send on Behalf, and primary-calendar permissions. Manage shared-mailbox sent-item copy settings and search for direct access assignments.
- **Groups and addressing:** Manage group members, owners, and sender access. Update supported SMTP or X500 addresses and address-list visibility on eligible objects. Some writes are blocked for recipients managed on-premises.
- **Effective group recipients:** From **Diagnostics and reporting → Effective group recipients**, expand live nested distribution and mail-enabled security group membership. Dynamic distribution groups use a point-in-time filter preview, which may differ from stored delivery membership. A Microsoft 365 Group is reported as one group mailbox; optional reader-only member rows do not indicate inbox delivery. The report uses Exchange read-only access (View-Only Recipients), writes no audit rows, and can export separate recipient and traversal-log CSVs. It is not a substitute for message trace.
- **Group delivery:** Main **[8] Investigate group delivery**, or **[8]** on a selected distribution group. Select the group and one recipient, or use `smtp:recipient@example.net` for a literal external address. Compare current paths with stored DDG membership and filter-preview paths separately, inspect sender controls, and optionally select a historical message. For group mailboxes, Members and Subscribers are separate evidence, not proof of inbox delivery. When coverage is incomplete, a missing path is unknown.
- **Mailbox triage:** From message-trace results use **[F]** to filter loaded rows, **[U]** to clear, then select a displayed row. Use **[I]** to investigate just that mailbox or **[C]** to export the selected trace case without more reads. The same mailbox investigation is under user mailbox **[6]** or shared mailbox **[8]**. It shows both forwarding settings and their precedence. Hidden Inbox-rule reads are opt-in and require the installed module/session to expose `Get-InboxRule -IncludeHidden`; denied or unsupported sections are labeled. Rules and forwarding are current configuration, not evidence they acted on the message.
- **Resource mailboxes:** Main **[9] Room and equipment inspector** reads booking behavior and localized primary-calendar permissions separately. Compare two resources or export only the inspected scope. The inspector offers no change actions.
- **Recipient creation:** Create cloud-managed shared mailboxes, distribution groups, and mail-enabled security groups.
- **Mail troubleshooting:** Run Message Trace V2 and export summaries or delivery details. Inspect accepted and remote domains, connectors, transport rules, organization transport settings, and DKIM signing configuration. The mail-flow diagnostics menu is for inspection and export.

**Example: create a shared mailbox.** Select **Create an Exchange recipient → Create shared mailbox**. Enter the part of the address before `@`. The toolkit calls `Get-AcceptedDomain` in the connected tenant and shows the complete addresses you can choose. Exchange’s default domain appears first, but the wizard still requires a selection unless you supply a matching `-PreferredCreationDomain`. The selected address is used as the new mailbox’s primary SMTP address.

**Example: check delivery.** Select **Message trace → [6] Search by Exchange trace ID** and pick the interval, or use the Internet Message-ID search and select the correct matching trace row. Choose trace ID for large sends. Lookup needs the Message Trace V2 read commands and the appropriate Exchange roles. Detail needs `Get-MessageTraceDetailV2` with explicit `StartDate` and `EndDate`; the tool uses a containing interval of at most ten days even in a longer search. The event CSV and its `.coverage.csv` companion are separate. `NoEvents` is distinct from `Failed` or `NotRequested`; `SearchComplete=False` identifies search truncation independently. SMTP acceptance, group expansion, mailbox delivery and reading are different observations.

### Microsoft Teams

- **User search:** Search by name, UPN, alias, SIP address, object ID, or assigned phone number. The user directory is indexed in memory for fast lookups; selected-user configuration is read from Teams.
- **Meeting policy:** Inspect direct and effective policy information, assign a named policy, or select **Global / Org-wide default** to remove the direct assignment. Removing the direct assignment does not remove a policy assigned through a group.
- **Phone and voice:** Assign, change, or remove supported phone-number assignments. Review the user’s dial plan, voice-routing policy, and Survivable Branch Appliance (SBA) policy. Choose named tenant policies individually or combine the selection with a phone-number assignment.
- **Reporting and bulk operations:** Export meeting-policy assignments, optionally including effective policy and source. Import meeting and phone/voice assignments from CSV.
- **Compare two users:** Main **[7] Compare two users** or selected user **[5]**. Compare live direct/effective policy and source, phone assignment categories, on-premises line, Enterprise Voice and caller-ID evidence. Missing reads are unknown, not equal. Optionally test the same digits with `Test-CsEffectiveTenantDialPlan` (if present). This tests normalization only and neither places a call nor changes a user. The CSV includes `Field`, `LeftValue`, `RightValue`, `LeftSource`, `RightSource`, `Comparison`, `Reason`, both identities and capture times.

**Example: choose a meeting policy.** Select **Manage a Teams user by identity or phone number → Manage Teams meeting policy**. The list comes from the tenant’s policy directory. Before assigning a named policy, the toolkit checks it again with `Get-CsTeamsMeetingPolicy`. If a new policy is missing from the picker, refresh the policy directory.

**Example: assign a voice routing policy and keep everything else.** Open **Manage Teams phone and voice configuration → Choose and assign tenant voice policies**. The wizard refreshes the tenant policy directory. Press **Enter** at the dial-plan and SBA prompts to leave them unchanged, select the routing policy, and review the proposed change before confirming. No local policy map is required for this interactive workflow.

### SharePoint Online and OneDrive

- **Site discovery:** Search SharePoint and OneDrive sites by URL or by a text fragment. Open the site inspector for more detail or export the cached site inventory.
- **Site administration:** View, export, add, and remove site collection administrators. Use a complete UPN or email address for an administrator change.
- **Storage and access:** View storage usage, manage supported manual quotas and site lock states, and request a supported OneDrive quota reset.
- **Custom-script window:** Allow new customizations on an eligible SharePoint site for up to 24 hours, or block them immediately. Blocking does not stop existing custom scripts.
- **Reporting and bulk operations:** View tenant configuration, export live site-sharing configuration, and import site-administrator or storage-quota changes from CSV.
- **Compare site settings:** Go to **SharePoint reports [3] → [4] Capture or resume a site snapshot**. Choose a fresh directory scope or enter explicit site URLs. Exact reads capture storage (integer MB), lock, sharing and custom-script settings when returned. Keep the `.manifest.json` file and matching `.manifest.records` directory together. **[5] Compare two snapshots** writes separate differences and coverage reports on request. Filtered, missing and unreadable sites do not prove deletion. Sharing configuration does not prove sharing activity.
- **Review custom-script windows:** **SharePoint reports [3] → [6] Review custom-script windows** reads the latest matching local audit v2 records, including later block requests, then queries site state. The local audit is not tenant-wide history. `Allowed`, `Blocked` and `Unknown` are live observations, not estimates from the log. Microsoft’s 24-hour reset is an upper bound, not a countdown.

**Example: export site information.** Use **Manage a SharePoint or OneDrive site** for one site’s inspector. Use **SharePoint reports and tenant configuration** to export cached inventory or request a live site-sharing report. The cached inventory is a snapshot; refresh it before relying on it for recent changes.

**Example: open a temporary custom-script window.** Select an approved, unlocked, non-root SharePoint site, then choose **[6] Manage custom scripts** > **[1] Allow custom scripts for up to 24 hours**. Confirm the site URL, then check that the menu or site inspector reports `Allowed`. Choose **[2] Block custom scripts now** when the customization is complete. The toolkit does not change this setting on OneDrive sites.

## Tenant-specific options

No tenant URL, email domain, or voice-policy naming convention is built into the tools. Supply local settings where needed:

| Option | When to use it |
| --- | --- |
| Exchange `-PreferredCreationDomain` | Preselect a domain in the creation wizard when it exists in the connected tenant’s accepted domains. |
| Exchange `-DefaultDistributionGroupOwner` | Pre-fill the owner prompt for group creation with a principal from your tenant. |
| Teams `-ApprovedMeetingPolicies` | Provide named policies approved for bulk assignment. |
| Teams `-DeprecatedMeetingPolicies` | Flag named policies to avoid. Deprecated policies are blocked in bulk imports; the interactive flow warns before continuing. |
| Teams `-VoicePolicyMapPath` | Load a local CSV mapping of site and route combinations for bulk voice assignments. |
| SharePoint `-SharePointAdminUrl` | Supply the SharePoint admin endpoint instead of entering it at startup. |
| All scripts `-OutputRoot` | Write audit logs and exports to a different folder. |

## Local profiles

Copy [`ToolkitProfile-Example.psd1`](ToolkitProfile-Example.psd1) to a file such as `local\work.local.psd1`. Replace the synthetic values with your own, and remove settings you don't need. For example, remove `VoicePolicyMapPath` until you have a real mapping CSV for bulk Teams voice assignments. The tools read this PowerShell **data file** at startup and never write back to it. Keep it local, and don't put credentials or tokens in it. A single profile can hold settings for all three tools; each reads only the settings it supports.

```powershell
# Use your saved settings.
.\M365-Teams-Admin.ps1 -ProfilePath '.\local\work.local.psd1'

# Keep the profile, but fetch the current tenant directories again.
.\M365-Teams-Admin.ps1 -ProfilePath '.\local\work.local.psd1' -RefreshCache

# Ignore the profile and reload live data for this run. SharePoint asks for its URL.
.\M365-SharePoint-Admin.ps1 -ProfilePath '.\local\work.local.psd1' -Fresh
```

Explicit command-line options override profile values. Relative paths **in the profile** are resolved from its folder. `-Fresh` ignores the profile without deleting it, skips reuse of the toolkit’s directory caches, and honors explicit command-line options. It does not sign you out or switch Microsoft 365 accounts; start in a fresh PowerShell window when changing accounts. To reset saved defaults permanently, edit or replace the local file. Running without `-ProfilePath` also skips applying saved defaults.

## Bulk CSV operations

Use the supplied templates as schemas. Keep their headers, replace all placeholder data, and store working copies outside Git.

| Service | Templates |
| --- | --- |
| Exchange | [Group members](ExchangeGroupMembers-Bulk-Template.csv), [group owners](ExchangeGroupOwners-Bulk-Template.csv), [mailbox delegates](ExchangeMailboxDelegates-Bulk-Template.csv) |
| Teams | [Meeting policies](TeamsMeetingPolicy-Bulk-Template.csv), [phone and voice assignments](TeamsVoice-Bulk-Template.csv) |
| SharePoint | [Site administrators](SharePointSiteAdmins-Bulk-Template.csv), [storage quotas](SharePointStorageQuota-Bulk-Template.csv) |

1. Start in the correct tenant and select the corresponding bulk import action.
2. Review the preflight results before confirming. Correct invalid rows and rerun preflight before applying the batch.
3. Review the result CSV and audit records after execution. A batch is not a transaction: an earlier successful write can remain in place if a later write fails. Check current state before retrying a failed or pending row.

An applied run writes a `Batch-Steps-v1-<BatchId>-*.csv` ledger next to the result CSV. You may enter a short ticket reference after confirmation; it does not change the input templates. Source row 2 is the first data row. One row can contain several separately recorded steps, such as Full Access and Send As or a phone number and three voice policies. The ledger includes `SchemaVersion`, `Service`, `TenantKey`, `ToolVersion`, `BatchId`, `TicketRef`, `RowNumber`, `CorrelationId`, `Operation`, `Step`, both identities/IDs, `Previous`, `Requested`, `Observed`, `WriteAccepted`, `Verified`, `Result`, `Reason` and `ObservedAtUtc`. The three state columns are JSON scalars: `null` is unavailable, `""` is a known empty direct assignment. Phone values are `number|type|category`; quota values are `quotaMB|warningMB`. Keep the original CSV unchanged and import phone/ID columns as text if viewing in a spreadsheet.

Use **Exchange bulk [4]**, **Teams main [8]**, or **SharePoint bulk [3] → Recheck previous batch**. Select that service's ledger from the same connected tenant; previews, old summary CSVs and mixed or malformed ledgers are rejected. The default is unresolved steps only. The new `Batch-Recheck-*.csv` links the original batch and correlation IDs and reports `NowMatches`, `StillDifferent`, `Unavailable` or `IdentityMismatch`. It does not alter or replay the old run. Matching today does not prove the old write caused the state. Full Access recheck does not verify AutoMapping; meeting-policy recheck checks direct assignment, not inheritance.

Use `-BulkPreviewOnly` to run an import’s live preflight and export the proposed changes without opening the apply flow. For example:

```powershell
.\M365-Exchange-Admin.ps1 -BulkPreviewOnly
```

This switch covers **bulk imports only**, so use the bulk menu for preview work. When ready to apply, rerun the tool without the switch and import the original input CSV. The toolkit runs preflight again using current service data; the preview report is not applied as input.

For **Teams meeting-policy imports**, provide the named policies approved for the batch. Unclassified and deprecated named policies are blocked in bulk.

```powershell
# Replace these names with policies from your tenant.
.\M365-Teams-Admin.ps1 -ApprovedMeetingPolicies 'Example Staff Meetings','Example Restricted Meetings'
```

For **Teams bulk phone and voice assignments**, copy [`TeamsVoicePolicyMap-Example.csv`](TeamsVoicePolicyMap-Example.csv) to a local file. Add one row per `Site` and `VoiceRouteType` combination with the exact tenant dial plan, voice-routing policy, and SBA policy. The map describes your organization’s policy combinations; the toolkit cannot infer those relationships from names alone. Leave `PhoneNumber` blank in the import CSV for a policy-only row.

A matching phone assignment must have the same target, full E.164 number (including any `;ext=` digits), type and `Primary` category. Private/Alternate lines are not promoted or replaced. The same nonblank number on two rows blocks the batch even across sites or number types. In meeting imports, `Global` clears the direct assignment; it does not remove a group assignment.

```powershell
.\M365-Teams-Admin.ps1 -VoicePolicyMapPath '.\local\TeamsVoicePolicyMap.csv'
```

## Caches, audit logs, and exports

- **Caches:** Exchange recipient, Teams user and policy, and SharePoint site directories are held in memory for the PowerShell window. If you rerun a tool in that window, it may offer to reuse its cache. Use the refresh menus for directory changes made elsewhere. Teams can refresh users and policies separately.
- **Connection identity:** The tools show the tenant ID or SharePoint admin URL on connect and before confirmations. The audit CSV records the Windows username separately from the Microsoft 365 administrator. If the account can't be verified, it is recorded as `Unknown`. SharePoint uses this value because its module does not expose the account. For reused Teams connections, the toolkit reads account metadata from the module's profile context when available. This is not a documented cmdlet; if the context does not provide a matching tenant ID and an account, the toolkit uses `Unknown`. Check the account shown by Microsoft at sign-in.
- **Audit and export paths:** By default, the scripts create `Output\Audit` for dated service-specific audit CSVs and `Output\Exports` for reports and bulk results, alongside the scripts. `*-Audit-v2-*.csv` files contain the new identity fields; older audit files retain their original schema. Use `-OutputRoot` to change the parent path, for example `.\M365-Exchange-Admin.ps1 -OutputRoot 'C:\Admin\ToolkitOutput'`.
- **Interpreting results:** `NoChange` and `Success` require matching reads. `Partial` means the row has both completed and failed steps; inspect the ledger. `PendingPropagation` means the service accepted the request but successful reads still differed. `VerificationFailed` means the read-back failed or acceptance was uncertain. Recheck those steps instead of retrying. `Failed` is a definite failure; only eligible SharePoint failures appear in a retry CSV for a new preflight. `NotAttempted` means the row or step did not run. A OneDrive quota reset is `AcceptedUnverified` because reading the post-reset quota cannot prove the tenant default took effect.
- **Evidence coverage:** `Complete` may have zero items. `Partial` has gaps or truncation. `Unavailable` is a read failure or unsupported capability. `Skipped` means the section was not requested. Use the reported source, time and scope to interpret any finding. Case exports carry one run ID; they do not include full event details, message bodies or rule bodies.
- **Handling output:** Exports can contain tenant identifiers, email addresses, phone numbers, permission assignments, and mail trace details. Store them in an approved location. Keep local profiles, mappings, audit logs, and exports out of source control.

## Troubleshooting

| Symptom | What to check |
| --- | --- |
| Module missing or a command is unavailable | Confirm you are in Windows PowerShell 5.1. Accept the install prompt for a missing module, or install it manually from an approved source. If the module loads but lacks a required command, note the reported version and update it in a fresh window. |
| Teams policy or directory object is missing | Confirm the signed-in tenant, then refresh the relevant policy, user, recipient, or site directory. |
| SharePoint startup fails | Check that `-SharePointAdminUrl` is the tenant’s admin endpoint, then verify the sign-in account has the needed SharePoint permissions. |
| SharePoint custom scripts are `Blocked` after being allowed | This is expected: [Microsoft resets the site setting to `Blocked` within 24 hours](https://learn.microsoft.com/en-us/sharepoint/allow-or-prevent-custom-script). There is no supported permanent per-site enable; the toolkit does not reapply the setting. |
| CSV import is blocked | Review the preflight result for missing headers, invalid target identities, wrong policy names, or an unmapped site/route. Compare the input against the corresponding template. |
| A write is still pending | Check the object in the service and review the audit or result CSV before resubmitting the change. |

When [reporting an issue](https://github.com/sliqdice/m365-administration-toolkit/issues), include the toolkit version, script name, Windows PowerShell and service-module versions, menu path, expected behavior, and exact error text with sensitive values removed.

## Validation status

GitHub Actions checks syntax, missing-module prompt behavior, profiles and the offline acceptance suite on Windows PowerShell 5.1. The offline suite loads script definitions by parsing, uses synthetic data and mocks, and needs no service module or tenant. To run it locally from the repository:

```powershell
powershell.exe -NoProfile -NonInteractive -File .\tests\Invoke-OfflineTests.ps1
```

The workflow also has an optional Windows job that installs and imports the real Microsoft modules from PowerShell Gallery in separate runners. It checks command availability without connecting to a tenant.

For service validation, see the [release checklist](RELEASE-VALIDATION.md), [Exchange checks](EXCHANGE-TESTING.md), [Teams checks](TEAMS-TESTING.md), and [SharePoint checks](SHAREPOINT-TESTING.md).

The `v1.5.1` testing pre-release updates Exchange and Teams hashtable syntax for Windows PowerShell 5.1; native validation of the correction is pending. It bundles independently versioned service editions: Exchange `1.4.1`, SharePoint `1.4.0`, and Teams `1.3.1`. To return to the prior operator experience, close the PowerShell window and run the original standalone scripts from a separately extracted, approved ZIP (stable `v1.3.0`, or `v1.4.0` pre-release if it was approved for your environment). Keep the newer audit/exports separately; switching scripts does not undo tenant changes.

## License

[MIT](LICENSE)
