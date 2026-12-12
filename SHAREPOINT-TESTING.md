# SharePoint Online testing

Run only `M365-SharePoint-Admin.ps1 -SharePointAdminUrl <admin-url>` in a fresh Windows PowerShell 5.1 window.

## Startup

- Confirm only `Microsoft.Online.SharePoint.PowerShell` is loaded by the script.
- Confirm the displayed SharePoint admin URL is correct.
- Confirm SharePoint connects successfully.
- Confirm SharePoint and OneDrive sites load when the cache is absent.
- Exit and run the same script again in the same window; confirm it connects to the specified endpoint before offering to continue or reload the site directory.
- From the main menu, run `[4] Force refresh SharePoint and OneDrive site directory`; confirm the timestamp and site counts update.
- With `-QuickLookup`, try an exact newly created site URL and a missing URL. Neither should enumerate the directory. A fragment search loads it once after confirmation.

## Read-only checks

- Search by exact site URL.
- Search by title or URL fragment.
- Search for a OneDrive site by its user URL fragment.
- View and export the site inspector. Confirm `CustomScriptState` matches the live site: `Blocked` for `True`, `Enabled`, or `1`; `Allowed` for `False`, `Disabled`, or `0`; and `Unknown` when the property is missing or unrecognized. Mock values not returned by the installed module.
- View and export site collection administrators.
- View storage usage and quotas.
- View tenant configuration.
- Export the cache-derived inventory.

## Snapshots and window review (future live checks)

1. In **reports [3] → [4] Capture or resume a site snapshot**, use a small explicit scope of approved sites, including OneDrive if relevant. Operator needs access to `Get-SPOSite -Identity`; site administrator rechecks also need access to `Get-SPOUser` for that site. Confirm estimated exact read count and the collection status for each site. Rerun for the same scope; choose directory scope only after confirming the expense of a fresh enumeration.
2. Keep the manifest and companion records directory together. Interrupt a test capture between sites and resume the frozen list. Successful observations keep their timestamps; retry failed reads separately. `Complete` means all targets have a recorded outcome, including failures; it does not mean every setting was returned.
3. In **reports [3] → [5]**, compare two scoped captures. Check the integer MB values, one known setting difference if available, equivalent URL/domain-list formatting and an excluded site. Inspect both the differences CSV and coverage CSV. `MissingFromInventory`, `NotInCurrentScope` and `Unavailable` are not deletion evidence. Compare against the existing exact live sharing report without interpreting configuration as sharing activity.
4. In **reports [3] → [6]**, review the local history after the approved Allow/read/Block/read sequence below. Verify the later block record is displayed and that the live state, not the audit result, drives the report. A denied or unreturned site property must show `Unknown`. The report must not alter or extend a window.

## Controlled write checks

- Add a test site collection administrator using a complete UPN.
- Remove the same test administrator.
- Confirm the configured site owner and final known administrator protections work.
- Change and restore a test site's manual storage quota, where supported.
- Change and restore a non-root test site's lock state.

### Custom-script window

- On an approved, unlocked, non-root SharePoint test site that starts `Blocked`, open **[6] Manage custom scripts**. Confirm the current state and the warning that Microsoft resets `Allowed` to `Blocked` within 24 hours.
- Select **[1] Allow custom scripts for up to 24 hours**. Press Enter to decline (default No) and confirm no change. Repeat with explicit approval; confirm live read-back and the inspector show `Allowed`, a yellow reset reminder appears, and the verified audit row records the temporary window.
- Select Allow again while `Allowed`; confirm the toolkit reports no change without another write.
- Select **[2] Block custom scripts now** and accept the default Yes. Confirm live read-back shows `Blocked` and the audit row is verified. Repeat Block and confirm no write is made. Blocking prevents new customizations; existing scripts continue to run.
- Confirm the OneDrive submenu is read-only, displays the current state, and accepts only `0` or `00`. On the tenant root site, confirm Allow is refused when `Blocked` and reports no change when already `Allowed`. Do not perform a root-site write for this checklist.
- On an approved non-root test site, confirm Allow is refused when `Blocked` in both `ReadOnly` and `NoAccess` with an instruction to unlock first. Confirm an already-`Allowed` locked site reports no change (mock this if needed). Restore the site's original lock state afterward.
- The 24-hour reset is Microsoft service behavior, not a toolkit timer or retry. Normally block again as soon as testing is done; if separately approved to observe the reset, check the site again within 24 hours without reapplying the setting.

## Bulk checks

- Preflight both SharePoint CSV templates.
- Confirm any invalid row blocks all writes.
- Cancel at the final confirmation.
- Run a small approved test file and inspect its result and retry CSV files.
- An accepted administrator or quota request with stale reads must be pending, not failed or retryable. A failed read-back is `VerificationFailed`. Use **bulk [3]** on the original ledger and compare the new report; use integer MB for both quota and warning and never infer that a site/principal was removed from an inaccessible read.
