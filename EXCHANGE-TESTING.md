# Exchange Online testing

Run only `M365-Exchange-Admin.ps1` in a fresh Windows PowerShell 5.1 window.

- Without tenant defaults, verify the creation wizard lists live accepted domains, requires an explicit address selection, and requires a group owner.

## Startup

- Confirm only `ExchangeOnlineManagement` is loaded by the script.
- Confirm Exchange connects successfully.
- Confirm the recipient directory loads when absent.
- Exit and run the same script again in the same window; confirm the cached directory can be continued or reloaded.
- Confirm `[0]` exits and `[00]` returns to Exchange Online administration from nested menus.
- From the main menu, run `[7] Force refresh Exchange recipient directory`; confirm the timestamp changes and the refreshed global cache is reused after relaunching the script in the same window.
- Repeat with `-QuickLookup`: exact SMTP/GUID hit and miss, a literal external trace address and a trace-ID search must not load the full directory. The first approved name/alias search loads it; the next reuses it.

## Read-only checks

- Resolve a user mailbox, shared mailbox, distribution group, and mail-enabled security group.
- View recipient inspectors.
- View shared-mailbox delegates.
- View permissions on a mailbox containing unresolved SID entries; confirm the SIDs remain visible without repeated `Resolve exact Exchange recipient` retries.
- View members and owners for both a distribution group and a mail-enabled security group; confirm each list is sorted alphabetically by `DisplayName`, with `Identity` used as the tie-breaker.
- Run a sender-only, recipient-only, and sender-to-recipient message trace.
- Open one delivery-detail result and export a summary.
- View mail-flow diagnostic sections.

## Effective group recipients (read-only)

Use approved, pre-existing fixtures in a test tenant and an account with the **View-Only Recipients** Exchange role. Addresses under `example.com` below are placeholders. Do not create fixtures or send messages from the report.

1. Start the Exchange script in Windows PowerShell 5.1. In the main menu select `[6] Effective group recipients`, enter the fixture's SMTP address (also try its alias and display name), and press Enter at the Microsoft 365 Group prompt unless testing reader rows. At the export prompt enter `y`.
2. Open `EffectiveGroupRecipients-YYYYMMDD-HHMMSS.csv` and `EffectiveGroupTraversal-YYYYMMDD-HHMMSS.csv` under `Output\Exports` (or the configured output root). Check that the root is at depth 0, a direct member is at depth 1, and first paths show each hop. Compare the counts with the summary and confirm neither viewing nor exporting adds an audit CSV row.
3. Repeat for each fixture:

   | Fixture | Expected result |
   | --- | --- |
   | Flat DG or mail-enabled security group (`flat@example.com`) | Direct recipients match `Get-DistributionGroupMember -Identity 'flat@example.com' -ResultSize Unlimited -ErrorAction Stop`. The group has one successful `StaticMembership` log row. Test both group types. |
   | Two levels (`two-level@example.com` → nested group → mailbox), with the mailbox also listed directly | One mailbox row at depth 1 with `PathCount=2`; both groups appear in the traversal log. |
   | Four levels (`four-level@example.com` → three nested groups → mailbox) | Mailbox at depth 4, all four group visits logged. If two branches reach a shared group, confirm both paths are logged and downstream `PathCount` increases without a cycle warning. |
   | Cycle (`cycle-a@example.com` → `cycle-b@example.com` → `cycle-a@example.com`) | If Exchange permits a cycle to exist in the fixture, the repeated edge is logged with `CycleSkipped=True`, the summary counts it, and other members are still reported. If no such fixture can exist, use mocked membership results for this case. |
   | External contact (`external-contact@example.com`) | The contact is a leaf with `RecipientType=MailContact` and `IsExternal=True`. |
   | Dynamic group (`dynamic@example.com`) | Inspect `Get-DynamicDistributionGroup -Identity 'dynamic@example.com' -ErrorAction Stop` for `RecipientFilter`, `RecipientContainer`, and `OrganizationalUnit`. Compare the direct preview with `Get-Recipient -RecipientPreviewFilter` using the group's filter and `-ResultSize Unlimited -ErrorAction Stop`; pass `-OrganizationalUnit` with the recipient container if present, otherwise the returned OU if present. Verify `ExpansionMethod=DynamicPreview`, a point-in-time note, and no blank OU argument when neither property is returned. |
   | Microsoft 365 Group (`unified@example.com`) | With default No, just one row: `RecipientType=GroupMailbox`, `Delivery=GroupMailbox`, with `MemberCount` matching `Get-UnifiedGroupLinks -Identity 'unified@example.com' -LinkType Members -ResultSize Unlimited -ErrorAction Stop`. Run again with `y`: preserve that row and add `Delivery=ReaderOnly` rows at the group's same depth/path. There must be no further traversal from reader rows, and they must not increase the unique delivery count. |
   | Empty group (`empty@example.com`) | Zero recipients; the members CSV is header-only. The group log shows success and a member count of 0. |
   | Group with 5,000+ members (`large@example.com`) | `TRUNCATED` appears in the console and `Status=Truncated` is recorded in the traversal CSV. The 5,000-node budget includes the root and visited paths, so a flat group has at most 4,999 reported recipients. No exception is thrown. |
   | Hidden-from-GAL group (`hidden@example.com`) | Resolve by primary SMTP address and verify live membership is reported despite the group being hidden from address lists. |

4. From `[1] Manage an Exchange recipient`, select a supported static group, open `[3] Manage membership and ownership`, and choose `[7] View effective recipients (nested)`. Confirm it reuses the selected group without a second search. Test `[0]` to go back and `[00]` to return to Exchange administration in the search and nested menus. On the main-menu report, enter a known user mailbox and confirm it is rejected without a membership lookup.
5. With an existing directory cache, rerun the report after a separately approved membership change and confirm the report reflects current membership without a directory refresh.

## Selected investigations (future live checks)

1. Use an existing, approved trace more than 48 hours old. Search by trace ID over an interval that contains it, also testing a 30-day search. Verify the selected recipient's detail call uses the containing UTC search interval (maximum ten days). Filter by recipient/status and try both pages of a filtered result; export events and coverage and compare the selected keys. In case exports, verify that no subject, message bodies, full event payloads or rule bodies are required.
2. For a known static/dynamic path, open main **[8] Investigate group delivery**. Use a single recipient and query current membership without trace first. Cross-check stored DDG results with `Get-DynamicDistributionGroupMember` and filter-preview results with the existing scoped preview; do not trigger a refresh. Try a missing/denied source. On an approved Microsoft 365 Group fixture, compare member and subscriber links separately. Then select an existing historical trace row; if no matching recipient event is found, historical delivery stays unconfirmed.
3. Use **Trace results [I]**, **User mailbox [6]**, or **Shared mailbox [8]** on authorized test mailboxes. Confirm forwarding destination follows `ForwardingAddress` before `ForwardingSmtpAddress`; preserve both configured values and inspect the mailbox-copy flag separately. Request rule details only for the selected mailbox. Test visible-only and hidden-rule coverage with the module/Exchange roles available to that operator. A trace event or mailbox rule only proves what the queried source exposes.
4. Use **main [9]** on a room and an equipment mailbox, including a non-English calendar folder. Check booking data against `Get-CalendarProcessing` and the primary calendar with the same read role. Test a denied permission read separately from booking. Export the two inspected resources and confirm there are no resource write options.

Use the minimum Exchange RBAC assignments that expose the needed read commands: recipient reads, Message Trace V2, mailbox/Inbox-rule reads, and resource/calendar reads can have different permissions. Microsoft documents that [Get-InboxRule](https://learn.microsoft.com/en-us/powershell/module/exchangepowershell/get-inboxrule?view=exchange-ps) does not work with Global Reader or View-Only Organization Management. Effective group recipients continues to need only recipient read access. A missing role or optional command must not disable unrelated menus.

## Controlled write checks

- Grant and revoke a test shared-mailbox delegate permission.
- Confirm targeted verification completes without a false final error.
- Add and remove a test distribution-group member and owner.
- Toggle a test group's external-sender setting and restore it.
- Add and remove a test SMTP alias on a cloud-managed test object.
- Create a test shared mailbox and verify both sent-item copy settings.
- Create a disposable cloud-managed mail-enabled security group; verify its type, primary SMTP address, owners, closed join/depart restrictions, external-sender setting, optional owner membership, audit record, and immediate availability in recipient search. Remove the test object manually after validation.
- Create a disposable cloud-managed mail-enabled security group; verify its type, primary SMTP address, owners, closed join/depart restrictions, external-sender setting, optional owner membership, audit record, and immediate availability in recipient search. Remove the test object manually after validation.

## Bulk checks

- Preflight each Exchange CSV template.
- Cancel at the final confirmation.
- Run a small approved test file for each schema and verify results with the step ledger and audit. From **bulk [4]** recheck the ledger, including a pending row. Verify original row numbers, add-before-remove owner execution, no new writes, and a separate report.
