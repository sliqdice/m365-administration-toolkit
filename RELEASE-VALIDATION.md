# Release validation checklist

## Isolation

- Exchange script contains no Teams or SharePoint module commands.
- Teams script contains no Exchange or SharePoint module commands.
- SharePoint script contains no Exchange or Teams module commands.
- No script imports Microsoft Graph or PnP PowerShell.
- No combined launcher is included.

## Runtime

- Windows PowerShell requirement is 5.1.
- Each script resolves `Output` relative to its own file when `-OutputRoot` is omitted.
- A newly loaded Exchange recipient directory passes schema and UTC timestamp validation.
- SharePoint uses the standard interactive `Connect-SPOService -Url` sign-in flow and validates the resulting administration session.
- Every service main menu exposes a confirmed force-refresh operation.
- Complete Teams user reads use a module-compatible `ResultSize`; current modules receive numeric value `2147483647`.
- No Teams search, export, or cache-refresh path passes the legacy literal `-ResultSize Unlimited`.
- Default Teams startup preloads the searchable user directory and stores it in a separate global PowerShell-window cache. With `-QuickLookup`, all three scripts authenticate and open the menu without eagerly loading directories. `-RefreshCache` still loads fresh at startup; `-Fresh -QuickLookup` defers a fresh first load.
- Re-running the Teams script in the same PowerShell window can reuse or reload that user cache.
- Cached user search builds UPN, alias, object-ID, and SIP indexes; partial display-name searches do not issue a tenant-wide read.
- Exact UPN/SIP/object-ID cache misses use one targeted `Get-CsOnlineUser -Identity` fallback before returning not found.
- Selected-user configuration and phone/policy/voice reads remain live rather than being served from the search cache.
- Teams cache refresh supports policy-only, user-only, and atomic all-cache refresh scopes.
- Cache refreshes build and validate replacement data before changing the active cache.
- Manual cache refreshes write success or failure details to the local service audit CSV.
- Windows SID permission entries are reported as unresolved principals without remote recipient retries.
- Exchange group member and owner results are sorted by display name and identity.
- The Exchange creation menu exposes separate distribution-group and mail-enabled security-group workflows.
- Mail-enabled security-group creation uses `New-DistributionGroup -Type Security` and verifies `MailUniversalSecurityGroup`.
- A missing module offers installation in `CurrentUser` scope. Declining or pressing Enter exits before sign-in; accepting installs and imports the module, then retries startup in the same window.
- If installation fails or the module remains unavailable, startup stops without signing in.
- No sign-in administrator UPN is hardcoded.

## Safety

- Interactive Teams voice-policy changes require explicit confirmation and skip unselected settings.
- Write operations retain state checks, verification, audit records, and safe retry behaviour.
- SharePoint custom-script changes confirm with Allow defaulting to No and Block to Yes, are read-only on OneDrive, refuse changing root or locked sites to Allowed, warn of Microsoft's 24-hour reset, and verify changes by live read-back.
- CSV imports retain complete preflight before writes.
- Preview, blocked preflight and declined confirmation do not write to the service. Verify all seven step-ledger schemas/operations against the matching audit v2 correlations. Recheck rejects mixed, mismatched or malformed context before target reads, generates a separate report and never submits a write.
- Read-only investigations label missing and partial evidence. Successful empty results do not look like denied reads; `VerificationFailed` and `PendingPropagation` are not retry candidates.
- Service caches have separate global names and schema versions.
- Audit filenames are service-specific.

## Navigation

- `[0]` means Back or Exit according to context.
- `[00]` returns to the current service's main menu.
- No `[000]` combined-services option is displayed.

## Testing pre-release and stable promotion

Publish `v1.5.1` on GitHub as the corrective testing pre-release, not as the latest stable release. The `v1.5.0` Windows PowerShell 5.1 CI jobs stopped while parsing the Exchange script; native validation of the correction is still required. Run the checks below:

1. Run `powershell.exe -NoProfile -NonInteractive -File .\tests\Invoke-OfflineTests.ps1` in Windows PowerShell 5.1, plus the original Windows startup smoke job (parse, module decline/install/failure, profile precedence). A PowerShell 7 offline pass does not replace this gate. The optional real-module workflow is opt-in and must not sign in.
2. In fresh Windows PowerShell 5.1 sessions with approved modules and fixtures, run the service checklists:
   - [Exchange](EXCHANGE-TESTING.md): open an actual trace older than 48 hours, then check known DDG stored membership vs filter preview and test selected mailbox/resource read coverage.
   - [Teams](TEAMS-TESTING.md): compare two representative users, including installed module assignment sources and optional normalization.
   - [SharePoint](SHAREPOINT-TESTING.md): capture, resume and compare an explicitly scoped site list; on an approved unlocked and non-root test site perform Allow → read → Block → read and check the read-only audit window review.
3. Record the Windows PowerShell and exact module versions, documented permissions, sections not returned, and trace/snapshot scope. Do not treat offline or module import checks as live tenant validation. Promote to stable only after the native Windows PowerShell 5.1, module compatibility and live service checks have been completed and reviewed.
