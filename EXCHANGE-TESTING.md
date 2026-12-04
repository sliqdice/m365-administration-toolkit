# Exchange Online testing

Run only `M365-Exchange-Admin.ps1` in a fresh Windows PowerShell 5.1 window.

- Without tenant defaults, verify the creation wizard lists live accepted domains, requires an explicit address selection, and requires a group owner.

## Startup

- Confirm only `ExchangeOnlineManagement` is loaded by the script.
- Confirm Exchange connects successfully.
- Confirm the recipient directory loads when absent.
- Exit and run the same script again in the same window; confirm the cached directory can be continued or reloaded.
- Confirm `[0]` exits and `[00]` returns to Exchange Online administration from nested menus.
- From the main menu, run `[6] Force refresh Exchange recipient directory`; confirm the timestamp changes and the refreshed global cache is reused after relaunching the script in the same window.

## Read-only checks

- Resolve a user mailbox, shared mailbox, distribution group, and mail-enabled security group.
- View recipient inspectors.
- View shared-mailbox delegates.
- View permissions on a mailbox containing unresolved SID entries; confirm the SIDs remain visible without repeated `Resolve exact Exchange recipient` retries.
- View members and owners for both a distribution group and a mail-enabled security group; confirm each list is sorted alphabetically by `DisplayName`, with `Identity` used as the tie-breaker.
- Run a sender-only, recipient-only, and sender-to-recipient message trace.
- Open one delivery-detail result and export a summary.
- View mail-flow diagnostic sections.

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
- Run a small approved test file and verify its result and retry CSV behaviour.
