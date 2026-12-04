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
- View and export the site inspector.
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

## Bulk checks

- Preflight both SharePoint CSV templates.
- Confirm any invalid row blocks all writes.
- Cancel at the final confirmation.
- Run a small approved test file and inspect its result and retry CSV files.
