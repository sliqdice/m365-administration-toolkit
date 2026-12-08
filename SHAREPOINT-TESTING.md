# SharePoint Online testing

Run only `M365-SharePoint-Admin.ps1 -SharePointAdminUrl <admin-url>` in a fresh Windows PowerShell 5.1 window.

## Startup

- Confirm only `Microsoft.Online.SharePoint.PowerShell` is loaded by the script.
- Confirm the displayed SharePoint admin URL is correct.
- Confirm SharePoint connects successfully.
- Confirm SharePoint and OneDrive sites load when the cache is absent.
- Exit and run the same script again in the same window; confirm it connects to the specified endpoint before offering to continue or reload the site directory.
- From the main menu, run `[4] Force refresh SharePoint and OneDrive site directory`; confirm the timestamp and site counts update.

## Read-only checks

- Search by exact site URL.
- Search by title or URL fragment.
- Search for a OneDrive site by its user URL fragment.
- View and export the site inspector. Confirm `CustomScriptState` matches the live site: `Blocked` for `True`, `Enabled`, or `1`; `Allowed` for `False`, `Disabled`, or `0`; and `Unknown` when the property is missing or unrecognized. Mock values not returned by the installed module.
- View and export site collection administrators.
- View storage usage and quotas.
- View tenant configuration.
- Export the cache-derived inventory.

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
