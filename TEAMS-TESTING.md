# Microsoft Teams testing

Run only `M365-Teams-Admin.ps1` in a fresh Windows PowerShell 5.1 window.

## Startup and cache persistence

- Confirm only `MicrosoftTeams` is loaded by the script.
- Confirm the module version is displayed.
- Confirm `Connect-MicrosoftTeams` succeeds and `Get-CsTenant` validation succeeds.
- Confirm the Teams policy directory loads when absent.
- Confirm the Teams user directory then loads during startup and reports a user count.
- Confirm startup does not use the legacy literal `-ResultSize Unlimited` with a numeric `ResultSize` module.
- Exit and run the same Teams script again in the same PowerShell window.
- Confirm both the cached policy directory and cached user directory are offered for reuse/reload instead of being downloaded automatically again.
- Close that PowerShell window, open a new one, and confirm the in-memory caches are naturally absent.
- With `-QuickLookup`, verify that exact UPN, SIP, GUID and phone searches and a failed exact search do not preload either directory. A partial search loads users on demand; a policy picker loads policy data on demand. `-QuickLookup -RefreshCache` loads both fresh at startup.

## User search

- Resolve a known valid user by exact UPN and confirm it resolves from the initialized directory without another tenant-wide user read.
- Resolve a known valid user by alias.
- Resolve a known valid user by object ID.
- Resolve a user by exact assigned phone number and confirm the dedicated phone-number lookup still works.
- Search by partial display name and confirm results appear immediately from the initialized directory.
- Repeat several partial-name searches and confirm no additional complete Teams user-directory load occurs.
- Enter a nonexistent exact UPN such as `nonexistent.user@example.invalid`; confirm one targeted live lookup is attempted and a clear not-found warning is returned without reloading the directory.
- Enter a nonexistent partial display name and confirm the script reports no cached match without reloading the directory.
- Confirm the closest multi-match results appear at the bottom and their selection numbers match the displayed users.

## Live selected-user configuration

- Select a user, view current Teams configuration, and confirm phone/policy/voice details are read live.
- Make an approved test change outside the toolkit, then view the user configuration again and confirm the live detail reflects the change without requiring a user-directory refresh.
- Restore the original configuration after testing.

## Cache refresh menu

- From the main menu, select `[6] Manage / refresh Microsoft Teams cached data`.
- Confirm `[1]` refreshes only the policy directory.
- Confirm `[2]` refreshes only the user directory and rebuilds the in-memory indexes.
- Confirm `[3]` builds and validates both replacements before committing either cache.
- Cancel each refresh once and confirm the existing cache remains usable.
- Perform an approved user-directory refresh and confirm the new load timestamp and user count are shown.
- From the policy-directory menu, confirm its refresh option refreshes policies only.

## Read and policy checks

- View current Teams configuration.
- Open the meeting-policy menu and cancel.
- View the live tenant policy directory.

## Two-user comparison (future live check)

1. Choose two authorized representative Teams users (for example, one known working and one affected). From main **[7]**, or user **[5]**, match the displayed UPNs and object IDs. Try a self-comparison and cancel without changes.
2. Compare the direct and effective meeting policy, inheritance, dial plan, voice routing, SBA direct policy, on-premises line, Enterprise Voice and number type/category. Check caller-ID policy metadata where the connected module/session exposes it. A successful no-number result is not the same as a phone read denied by the service.
3. With `Test-CsEffectiveTenantDialPlan` available, enter the same approved synthetic dialed input for both users; verify normalization and match rule where returned. This does not test route selection, carriers, or call completion. Repeat with the command unavailable in a mocked session and check for `Unknown`/unavailable evidence, not a failed call.
4. Compare the console with the optional CSV. No write, copy-settings or place-call action should be offered. Use a role limited to the Teams policy/voice read cmdlets needed for the selected diagnostic.

## Controlled write checks

- Assign or change a test phone number.
- Remove the same test phone number.
- Without any local map, open the voice selector and confirm it lists current named dial plans, routing policies and SBA policies from the signed-in tenant.
- Select one or two named policies and skip the others. Confirm the preview says “No change” for each skipped setting; after confirmation, verify only the selected policies changed.
- Cancel from each selector and from the final preview. Verify there were no grants. Repeat in a tenant with no named SBA policy.
- Try a phone number and policies together. Delete or rename a selected test policy before validation and verify the script stops before assigning the phone number.
- Assign a test meeting policy, verify it, and restore the original policy.

## Bulk checks

- Preflight meeting-policy and voice CSV templates.
- Cancel at the final confirmation.
- Run a small approved test file and inspect the result CSV.
- Verify that matching direct meeting policies produce no grants, removing a direct assignment does not claim effective Global when a group policy still applies, and a stopped row is `NotAttempted`. Verify conflicting nonblank phone numbers are flagged on all affected rows; extensions and blank policy-only rows remain distinct. Inspect `Private`, `Alternate` or unavailable category cases without replacing them.
- From **main [8]** recheck both ledger types. Check exact primary category, normalized full number, type and each requested direct policy independently. Verify original results are not changed.
- Export meeting-policy assignments and confirm its live complete Teams user read succeeds under MicrosoftTeams 7.8.0.
